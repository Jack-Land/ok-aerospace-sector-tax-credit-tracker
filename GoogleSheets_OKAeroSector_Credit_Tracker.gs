// ============================================================
//  Oklahoma Form 564 Aerospace Tax Credit Tracker
//  Google Apps Script — paste into Tools > Apps Script,
//  then click Run > buildTracker
// ============================================================

function buildTracker() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  // Remove default sheet and any existing tracker sheets
  const existingNames = ["📖 Instructions", "Dashboard", "Buckets", "Log"];
  existingNames.forEach(name => {
    const s = ss.getSheetByName(name);
    if (s) ss.deleteSheet(s);
  });
  // Delete any remaining blank sheets safely
  ss.getSheets().forEach(s => {
    if (ss.getSheets().length > 1) ss.deleteSheet(s);
  });

  // ── Build sheets in order ──────────────────────────────────
  buildInstructions(ss);
  buildDashboard(ss);
  buildBuckets(ss);
  buildLog(ss);

  // Activate Instructions tab on open
  ss.setActiveSheet(ss.getSheetByName("📖 Instructions"));

  SpreadsheetApp.getUi().alert("✅ Form 564 Tracker built successfully!\n\nStart on the 📖 Instructions tab, then fill in your data on the Buckets and Log sheets.");
}

// ═══════════════════════════════════════════════════════════════
//  COLOR PALETTE
// ═══════════════════════════════════════════════════════════════
const C = {
  navy:        "#1B3A6B",
  navyLight:   "#2E5BA8",
  sky:         "#D6E4F0",
  gold:        "#C8A951",
  goldLight:   "#FFF3CD",
  white:       "#FFFFFF",
  lightGray:   "#F5F5F5",
  medGray:     "#D9D9D9",
  green:       "#1E7E34",
  greenLight:  "#D4EDDA",
  red:         "#C0392B",
  redLight:    "#FDECEA",
  amberLight:  "#FDEBD0",
  blueLight:   "#DBEAFE",
  inputBlue:   "#0000CC",
  black:       "#000000",
  darkText:    "#222222",
  mutedText:   "#555555",
};

// ═══════════════════════════════════════════════════════════════
//  HELPER FUNCTIONS
// ═══════════════════════════════════════════════════════════════
function getRange(sheet, row, col, numRows=1, numCols=1) {
  return sheet.getRange(row, col, numRows, numCols);
}

function styleHeader(range, bgColor, textColor=C.white, fontSize=11, bold=true) {
  range.setBackground(bgColor)
       .setFontColor(textColor)
       .setFontFamily("Arial")
       .setFontSize(fontSize)
       .setFontWeight(bold ? "bold" : "normal")
       .setVerticalAlignment("middle")
       .setWrap(true);
}

function styleInput(range) {
  range.setBackground(C.goldLight)
       .setFontColor(C.inputBlue)
       .setFontFamily("Arial")
       .setFontSize(11)
       .setFontWeight("bold")
       .setHorizontalAlignment("center")
       .setVerticalAlignment("middle");
}

function styleCalc(range, bgColor=C.white, textColor=C.black) {
  range.setBackground(bgColor)
       .setFontColor(textColor)
       .setFontFamily("Arial")
       .setFontSize(11)
       .setHorizontalAlignment("center")
       .setVerticalAlignment("middle");
}

function addBorder(range) {
  range.setBorder(true, true, true, true, true, true, "#AAAAAA",
    SpreadsheetApp.BorderStyle.SOLID);
}

function sectionHeader(sheet, row, startCol, endCol, text, bg=C.navy, fg=C.white, size=12) {
  const range = sheet.getRange(row, startCol, 1, endCol - startCol + 1);
  range.merge()
       .setValue("  " + text)
       .setBackground(bg)
       .setFontColor(fg)
       .setFontFamily("Arial")
       .setFontSize(size)
       .setFontWeight("bold")
       .setVerticalAlignment("middle");
  sheet.setRowHeight(row, 28);
  addBorder(range);
}

function instructionRow(sheet, row, icon, text, bg=C.white) {
  sheet.setRowHeight(row, 50);
  const iconCell = sheet.getRange(row, 2);
  iconCell.setValue(icon)
          .setBackground(bg)
          .setFontSize(16)
          .setHorizontalAlignment("center")
          .setVerticalAlignment("middle");
  addBorder(iconCell);

  const textRange = sheet.getRange(row, 3, 1, 2);
  textRange.merge()
           .setValue(text)
           .setBackground(bg)
           .setFontColor(C.darkText)
           .setFontFamily("Arial")
           .setFontSize(10)
           .setVerticalAlignment("middle")
           .setWrap(true);
  addBorder(textRange);
}

// ═══════════════════════════════════════════════════════════════
//  SHEET 1 — INSTRUCTIONS
// ═══════════════════════════════════════════════════════════════
function buildInstructions(ss) {
  const sh = ss.insertSheet("📖 Instructions", 0);
  sh.setTabColor(C.navy);
  SpreadsheetApp.getActiveSpreadsheet().setActiveSheet(sh);
  sh.setHiddenGridlines(true);

  sh.setColumnWidth(1, 20);   // A – margin
  sh.setColumnWidth(2, 60);   // B – icon
  sh.setColumnWidth(3, 400);  // C – content left
  sh.setColumnWidth(4, 400);  // D – content right
  sh.setColumnWidth(5, 20);   // E – margin

  // ── Title ──
  sh.setRowHeight(1, 10);
  sh.setRowHeight(2, 48);
  const title = sh.getRange(2, 2, 1, 3).merge();
  title.setValue("📋  Oklahoma Form 564 — Aerospace Tax Credit Tracker")
       .setBackground(C.navy).setFontColor(C.white)
       .setFontFamily("Arial").setFontSize(18).setFontWeight("bold")
       .setHorizontalAlignment("center").setVerticalAlignment("middle");
  addBorder(title);

  sh.setRowHeight(3, 22);
  const sub = sh.getRange(3, 2, 1, 3).merge();
  sub.setValue("Read this every tax season. It takes 5 minutes and will save you from costly mistakes.")
     .setBackground(C.gold).setFontColor(C.white)
     .setFontFamily("Arial").setFontSize(10).setFontStyle("italic")
     .setHorizontalAlignment("center").setVerticalAlignment("middle");
  addBorder(sub);

  // ── Part 1: How the Credit Works ──
  sh.setRowHeight(4, 12);
  sectionHeader(sh, 5, 2, 4, "PART 1 — How the Credit Works");

  const p1 = [
    ["💡", "You get a $5,000 Oklahoma income tax credit each year you are a qualified aerospace engineer employed in Oklahoma — for up to 5 years. That's a maximum of $25,000 lifetime."],
    ["🪣", "Think of each year's $5,000 as its own individual BUCKET. Each bucket has its own independent 5-year expiration clock, starting from the tax year it was established."],
    ["⏳", "Example: A bucket established in tax year 2022 expires after tax year 2027 (2022 + 5). Any unused money in that bucket after 2027 is permanently forfeited."],
    ["🚫", "The credit is NON-REFUNDABLE — it can only reduce your Oklahoma tax liability to zero. If your liability is less than $5,000, the unused portion carries forward within that bucket's 5-year window."],
    ["📋", "Form 564 collapses all carryover into a single Line 2. This tracker exists because the form does NOT track individual buckets — that's your job, and this spreadsheet does it for you."],
    ["📅", "The credit program is currently authorized through tax year 2032."],
  ];
  p1.forEach(([icon, text], i) => {
    instructionRow(sh, 6 + i, icon, text, i % 2 === 0 ? C.sky : C.white);
  });

  // ── Part 2: Annual Checklist ──
  sh.setRowHeight(13, 12);
  sectionHeader(sh, 14, 2, 4, "PART 2 — Your Annual Tax Season Checklist  (do these steps in order)");

  const p2 = [
    ["①", "FIND last year's Oklahoma return.\n→ Look at Form 511-CR. Find the line for 'Credit for Employees in the Aerospace Sector.'\n→ Note the exact dollar amount you claimed. This is your entry for the Log sheet."],
    ["②", "OPEN the Log sheet in this tracker.\n→ Add a new row for the tax year you just filed.\n→ Enter: the tax year, amount claimed, which bucket year you drew from, and your OK tax liability."],
    ["③", "CHECK the Buckets sheet.\n→ Confirm the 'Used' and 'Remaining' columns updated correctly.\n→ Check the Status column — are any buckets expiring within the next 1–2 years?"],
    ["④", "REVIEW the Dashboard.\n→ Confirm Total Remaining looks right.\n→ Note how many active buckets remain."],
    ["⑤", "DECIDE what to claim THIS year.\n→ Always draw from your OLDEST bucket first (FIFO — it expires soonest).\n→ Claim up to your Oklahoma tax liability (nonrefundable — can't exceed what you owe).\n→ Unclaimed remainder carries forward within that bucket's 5-year window."],
    ["⑥", "FILL OUT Form 564.\n→ Line 1: $5,000 if still in your first 5 years of qualifying employment.\n→ Line 2: Sum of all active carryover bucket balances.\n→ Line 3: Line 1 + Line 2. Transfer to Form 511-CR."],
  ];
  p2.forEach(([icon, text], i) => {
    sh.setRowHeight(15 + i, 70);
    const iconCell = sh.getRange(15 + i, 2);
    iconCell.setValue(icon)
            .setBackground(C.blueLight)
            .setFontSize(16).setFontWeight("bold")
            .setHorizontalAlignment("center").setVerticalAlignment("top");
    addBorder(iconCell);
    const textRange = sh.getRange(15 + i, 3, 1, 2).merge();
    textRange.setValue(text)
             .setBackground(C.blueLight)
             .setFontColor(C.darkText).setFontFamily("Arial").setFontSize(10)
             .setVerticalAlignment("top").setWrap(true);
    addBorder(textRange);
  });

  // ── Part 3: Watch-Outs ──
  sh.setRowHeight(22, 12);
  sectionHeader(sh, 23, 2, 4, "PART 3 — Common Mistakes to Avoid");

  const p3 = [
    ["⛔", "DON'T claim from an expired bucket. A bucket from year Y expires after year Y+5. The state won't automatically catch this — you are responsible.", C.redLight],
    ["⛔", "DON'T claim more than your Oklahoma tax liability. The credit is nonrefundable. Excess carries forward within the window, it does not become a refund.", C.redLight],
    ["⛔", "DON'T skip years without updating this log. Losing track of which buckets are active is the #1 way people forfeit credit they've rightfully earned.", C.redLight],
    ["✅", "DO use FIFO — always draw from your oldest active bucket first. Newest buckets have the most time left, so prioritize the ones about to expire.", C.greenLight],
    ["✅", "DO attach a new Form 564 every year you claim the credit, including carryover years. A separate form is required each year.", C.greenLight],
    ["✅", "DO keep your diploma/transcript accessible. You only submit it the first year, but it's good to have on hand in case of audit.", C.greenLight],
  ];
  p3.forEach(([icon, text, bg], i) => {
    instructionRow(sh, 24 + i, icon, text, bg);
  });

  // ── Part 4: Color Guide ──
  sh.setRowHeight(31, 12);
  sectionHeader(sh, 32, 2, 4, "PART 4 — How to Use This Spreadsheet");

  const p4 = [
    ["🔵", "BLUE TEXT cells on the Buckets and Log sheets are your manual inputs. Only edit blue cells.", C.sky],
    ["⚫", "BLACK TEXT cells are formulas that calculate automatically. Do not edit these.", C.white],
    ["🟡", "YELLOW/GOLD background = input cell waiting for your data.", C.goldLight],
    ["🟢", "Green 'Active' or 'Partial' status = bucket has remaining credit and has not expired.", C.greenLight],
    ["⛔", "Red 'EXPIRED' status = 5-year window has passed. That credit is permanently forfeited.", C.redLight],
    ["📊", "Workflow: Fill in Buckets first (once), then add a row to Log each tax season. Dashboard updates automatically.", C.blueLight],
  ];
  p4.forEach(([icon, text, bg], i) => {
    instructionRow(sh, 33 + i, icon, text, bg);
  });

  // ── Footer ──
  sh.setRowHeight(40, 10);
  sh.setRowHeight(41, 20);
  const footer = sh.getRange(41, 2, 1, 3).merge();
  footer.setValue("Source: Oklahoma Statutes 68 OS §2357.301 & §2357.304 · Rule 710:50-15-109 · Credit expires after tax year 2032 · Consult a tax professional for advice specific to your situation.")
        .setBackground(C.medGray).setFontColor(C.mutedText)
        .setFontFamily("Arial").setFontSize(8).setFontStyle("italic")
        .setHorizontalAlignment("center").setVerticalAlignment("middle");
  addBorder(footer);
}

// ═══════════════════════════════════════════════════════════════
//  SHEET 2 — DASHBOARD
// ═══════════════════════════════════════════════════════════════
function buildDashboard(ss) {
  const sh = ss.insertSheet("Dashboard", 1);
  sh.setTabColor(C.navyLight);
  sh.setHiddenGridlines(true);

  sh.setColumnWidth(1, 20);   // A margin
  sh.setColumnWidth(2, 160);  // B
  sh.setColumnWidth(3, 160);  // C
  sh.setColumnWidth(4, 160);  // D
  sh.setColumnWidth(5, 160);  // E
  sh.setColumnWidth(6, 160);  // F
  sh.setColumnWidth(7, 20);   // G margin

  // ── Title ──
  sh.setRowHeight(1, 10);
  sh.setRowHeight(2, 44);
  const title = sh.getRange(2, 2, 1, 5).merge();
  title.setValue("Oklahoma Form 564 — Aerospace Tax Credit Tracker")
       .setBackground(C.navy).setFontColor(C.white)
       .setFontFamily("Arial").setFontSize(16).setFontWeight("bold")
       .setHorizontalAlignment("center").setVerticalAlignment("middle");
  addBorder(title);

  sh.setRowHeight(3, 20);
  const sub = sh.getRange(3, 2, 1, 5).merge();
  sub.setValue("$5,000/yr · Up to 5 Years · 5-Year Carryover Per Bucket · Max $25,000 Lifetime")
     .setBackground(C.gold).setFontColor(C.white)
     .setFontFamily("Arial").setFontSize(9).setFontStyle("italic")
     .setHorizontalAlignment("center").setVerticalAlignment("middle");
  addBorder(sub);

  // ── KPI Cards ──
  sh.setRowHeight(4, 12);
  sh.setRowHeight(5, 56);
  sh.setRowHeight(6, 20);

  const kpis = [
    { col: 2, label: "Total Established",  formula: "=Buckets!I3", fmt: "$#,##0", color: C.navy },
    { col: 3, label: "Total Used",          formula: "=Buckets!I4", fmt: "$#,##0", color: C.navy },
    { col: 4, label: "Total Remaining",     formula: "=Buckets!I5", fmt: "$#,##0", color: C.green },
    { col: 5, label: "Active Buckets",      formula: "=Buckets!I6", fmt: "0",      color: C.navy },
    { col: 6, label: "Lifetime Max",        formula: "25000",        fmt: "$#,##0", color: C.navy },
  ];

  kpis.forEach(({ col, label, formula, fmt, color }) => {
    const valCell = sh.getRange(5, col);
    valCell.setValue(formula)
           .setBackground(color).setFontColor(C.white)
           .setFontFamily("Arial").setFontSize(20).setFontWeight("bold")
           .setHorizontalAlignment("center").setVerticalAlignment("middle")
           .setNumberFormat(fmt);
    addBorder(valCell);

    const lblCell = sh.getRange(6, col);
    lblCell.setValue(label)
           .setBackground(C.medGray).setFontColor("#444444")
           .setFontFamily("Arial").setFontSize(8).setFontWeight("bold")
           .setHorizontalAlignment("center").setVerticalAlignment("middle");
    addBorder(lblCell);
  });

  // ── Bucket Status Table ──
  sh.setRowHeight(7, 12);
  sectionHeader(sh, 8, 2, 6, "Bucket-by-Bucket Status");

  sh.setRowHeight(9, 22);
  const bHeaders = ["Bucket (Tax Year)", "Established", "Used", "Remaining", "Expires"];
  bHeaders.forEach((h, i) => {
    const cell = sh.getRange(9, 2 + i);
    cell.setValue(h).setBackground(C.navyLight).setFontColor(C.white)
        .setFontFamily("Arial").setFontSize(9).setFontWeight("bold")
        .setHorizontalAlignment("center").setVerticalAlignment("middle");
    addBorder(cell);
  });
  // Status header
  // (we only have 5 cols B-F for data, let's add status in a note or combine)
  // Actually let's add a 6th column for status — shift margin to col 7
  const statusHdr = sh.getRange(9, 6);
  statusHdr.setValue("Status").setBackground(C.navyLight).setFontColor(C.white)
           .setFontFamily("Arial").setFontSize(9).setFontWeight("bold")
           .setHorizontalAlignment("center").setVerticalAlignment("middle");
  addBorder(statusHdr);

  for (let i = 0; i < 5; i++) {
    const row = 10 + i;
    const bRow = i + 2; // Buckets sheet data rows start at 2
    sh.setRowHeight(row, 22);
    const bg = i % 2 === 0 ? C.white : C.sky;

    const formulas = [
      `=IF(Buckets!B${bRow}<>"",Buckets!B${bRow},"—")`,
      `=IF(Buckets!C${bRow}<>"",Buckets!C${bRow},"")`,
      `=IF(Buckets!D${bRow}<>"",Buckets!D${bRow},"")`,
      `=IF(Buckets!E${bRow}<>"",Buckets!E${bRow},"")`,
      `=IF(Buckets!F${bRow}<>"",Buckets!F${bRow},"")`,
      `=IF(Buckets!G${bRow}<>"",Buckets!G${bRow},"")`,
    ];
    const fmts = ["0", "$#,##0", "$#,##0", "$#,##0", "0", "@"];

    formulas.forEach((f, j) => {
      const cell = sh.getRange(row, 2 + j);
      cell.setFormula(f).setBackground(bg)
          .setFontFamily("Arial").setFontSize(10)
          .setHorizontalAlignment("center").setVerticalAlignment("middle")
          .setNumberFormat(fmts[j]);
      addBorder(cell);
    });
  }

  // ── Annual Log Summary ──
  sh.setRowHeight(16, 12);
  sectionHeader(sh, 17, 2, 6, "Annual Credit Usage Log  (from Log sheet)");

  sh.setRowHeight(18, 22);
  const lHeaders = ["Tax Year", "Amount Claimed", "Bucket Year Drawn", "OK Tax Liability", "Notes"];
  lHeaders.forEach((h, i) => {
    const cell = sh.getRange(18, 2 + i);
    cell.setValue(h).setBackground(C.navyLight).setFontColor(C.white)
        .setFontFamily("Arial").setFontSize(9).setFontWeight("bold")
        .setHorizontalAlignment("center").setVerticalAlignment("middle");
    addBorder(cell);
  });

  for (let i = 0; i < 10; i++) {
    const row = 19 + i;
    const lRow = i + 2;
    sh.setRowHeight(row, 20);
    const bg = i % 2 === 0 ? C.white : C.sky;

    const formulas = [
      `=IF(Log!B${lRow}<>"",Log!B${lRow},"")`,
      `=IF(Log!C${lRow}<>"",Log!C${lRow},"")`,
      `=IF(Log!D${lRow}<>"",Log!D${lRow},"")`,
      `=IF(Log!E${lRow}<>"",Log!E${lRow},"")`,
      `=IF(Log!F${lRow}<>"",Log!F${lRow},"")`,
    ];
    const fmts = ["0", "$#,##0", "0", "$#,##0", "@"];

    formulas.forEach((f, j) => {
      const cell = sh.getRange(row, 2 + j);
      cell.setFormula(f).setBackground(bg)
          .setFontFamily("Arial").setFontSize(10)
          .setHorizontalAlignment("center").setVerticalAlignment("middle")
          .setNumberFormat(fmts[j]);
      addBorder(cell);
    });
  }

  // ── Footer ──
  sh.setRowHeight(30, 10);
  sh.setRowHeight(31, 18);
  const footer = sh.getRange(31, 2, 1, 5).merge();
  footer.setValue("ℹ  Blue cells on the Buckets and Log sheets are your only manual inputs. This dashboard updates automatically.")
        .setBackground(C.goldLight).setFontColor(C.mutedText)
        .setFontFamily("Arial").setFontSize(9).setFontStyle("italic")
        .setHorizontalAlignment("center").setVerticalAlignment("middle");
  addBorder(footer);
}

// ═══════════════════════════════════════════════════════════════
//  SHEET 3 — BUCKETS
// ═══════════════════════════════════════════════════════════════
function buildBuckets(ss) {
  const sh = ss.insertSheet("Buckets", 2);
  sh.setTabColor(C.green);
  sh.setHiddenGridlines(true);

  sh.setColumnWidth(1, 20);   // A margin
  sh.setColumnWidth(2, 80);   // B bucket #
  sh.setColumnWidth(3, 160);  // C tax year (INPUT)
  sh.setColumnWidth(4, 160);  // D established
  sh.setColumnWidth(5, 160);  // E used
  sh.setColumnWidth(6, 160);  // F remaining
  sh.setColumnWidth(7, 130);  // G expires
  sh.setColumnWidth(8, 160);  // H status
  sh.setColumnWidth(9, 20);   // I margin
  sh.setColumnWidth(10, 200); // J summary labels
  sh.setColumnWidth(11, 140); // K summary values

  // ── Title ──
  sh.setRowHeight(1, 10);
  sh.setRowHeight(2, 36);
  const title = sh.getRange(2, 2, 1, 7).merge();
  title.setValue("🪣  Bucket Tracker — Each $5,000 Credit Year")
       .setBackground(C.navy).setFontColor(C.white)
       .setFontFamily("Arial").setFontSize(14).setFontWeight("bold")
       .setHorizontalAlignment("center").setVerticalAlignment("middle");
  addBorder(title);

  sh.setRowHeight(3, 18);
  const sub = sh.getRange(3, 2, 1, 7).merge();
  sub.setValue("Enter each tax year you were eligible in column C (blue). Everything else calculates automatically.")
     .setBackground(C.sky).setFontColor("#444444")
     .setFontFamily("Arial").setFontSize(9).setFontStyle("italic")
     .setHorizontalAlignment("center").setVerticalAlignment("middle");
  addBorder(sub);

  // ── Column Headers ──
  sh.setRowHeight(4, 28);
  const headers = ["Bucket #", "Tax Year\nEstablished\n(INPUT)", "Amount\nEstablished", "Total Used\n(all years)", "Remaining", "Expires\n(Tax Year)", "Status"];
  headers.forEach((h, i) => {
    const cell = sh.getRange(4, 2 + i);
    cell.setValue(h).setBackground(C.navyLight).setFontColor(C.white)
        .setFontFamily("Arial").setFontSize(9).setFontWeight("bold")
        .setHorizontalAlignment("center").setVerticalAlignment("middle").setWrap(true);
    addBorder(cell);
  });

  // ── 5 Bucket Rows ──
  for (let i = 0; i < 5; i++) {
    const row = 5 + i;
    sh.setRowHeight(row, 28);
    const bg = i % 2 === 0 ? C.white : C.sky;

    // B – Bucket number
    const bNum = sh.getRange(row, 2);
    bNum.setValue(i + 1).setBackground(bg)
        .setFontFamily("Arial").setFontSize(12).setFontWeight("bold")
        .setHorizontalAlignment("center").setVerticalAlignment("middle");
    addBorder(bNum);

    // C – Tax Year INPUT
    const inputCell = sh.getRange(row, 3);
    inputCell.setBackground(C.goldLight).setFontColor(C.inputBlue)
             .setFontFamily("Arial").setFontSize(12).setFontWeight("bold")
             .setHorizontalAlignment("center").setVerticalAlignment("middle")
             .setNumberFormat("0");
    addBorder(inputCell);

    // D – Established ($5,000 if year entered)
    const estCell = sh.getRange(row, 4);
    estCell.setFormula(`=IF(C${row}<>"",5000,"")`)
           .setBackground(bg).setFontFamily("Arial").setFontSize(11)
           .setHorizontalAlignment("center").setVerticalAlignment("middle")
           .setNumberFormat("$#,##0");
    addBorder(estCell);

    // E – Total Used (SUMIF from Log sheet, matching bucket year)
    const usedCell = sh.getRange(row, 5);
    usedCell.setFormula(`=IF(C${row}<>"",SUMIF(Log!D:D,C${row},Log!C:C),"")`)
            .setBackground(bg).setFontFamily("Arial").setFontSize(11)
            .setHorizontalAlignment("center").setVerticalAlignment("middle")
            .setNumberFormat("$#,##0");
    addBorder(usedCell);

    // F – Remaining
    const remCell = sh.getRange(row, 6);
    remCell.setFormula(`=IF(C${row}<>"",D${row}-E${row},"")`)
           .setBackground(bg).setFontFamily("Arial").setFontSize(11)
           .setHorizontalAlignment("center").setVerticalAlignment("middle")
           .setNumberFormat("$#,##0");
    addBorder(remCell);

    // G – Expires
    const expCell = sh.getRange(row, 7);
    expCell.setFormula(`=IF(C${row}<>"",C${row}+5,"")`)
           .setBackground(bg).setFontFamily("Arial").setFontSize(11)
           .setHorizontalAlignment("center").setVerticalAlignment("middle")
           .setNumberFormat("0");
    addBorder(expCell);

    // H – Status
    const statCell = sh.getRange(row, 8);
    statCell.setFormula(
      `=IF(C${row}="","",IF(G${row}<YEAR(TODAY()),"⛔ EXPIRED",IF(F${row}<=0,"✅ Fully Used",IF(E${row}>0,"🔶 Partially Used","🟢 Active"))))`
    ).setBackground(bg).setFontFamily("Arial").setFontSize(10).setFontWeight("bold")
     .setHorizontalAlignment("center").setVerticalAlignment("middle");
    addBorder(statCell);
  }

  // ── Summary Block (cols J–K) ──
  sh.setRowHeight(2, 36); // already set
  const sumTitle = sh.getRange(2, 10, 1, 2).merge();
  sumTitle.setValue("Summary").setBackground(C.navy).setFontColor(C.white)
          .setFontFamily("Arial").setFontSize(12).setFontWeight("bold")
          .setHorizontalAlignment("center").setVerticalAlignment("middle");
  addBorder(sumTitle);

  const summaryItems = [
    ["Total Established ($)", "=SUMIF(D5:D9,\">0\")", "$#,##0"],
    ["Total Used ($)",        "=IFERROR(SUMIF(E5:E9,\">0\"),0)", "$#,##0"],
    ["Total Remaining ($)",   "=IFERROR(SUMIF(F5:F9,\">0\"),0)", "$#,##0"],
    ["Active Buckets",        "=COUNTIF(H5:H9,\"*Active*\")+COUNTIF(H5:H9,\"*Partial*\")", "0"],
    ["Lifetime Max ($)",      "=25000", "$#,##0"],
    ["% of Credit Used",      "=IFERROR(I4/I3,0)", "0.0%"],
  ];

  summaryItems.forEach(([label, formula, fmt], i) => {
    const row = 3 + i;
    sh.setRowHeight(row, 24);
    const bg = i % 2 === 0 ? C.sky : C.white;

    const lCell = sh.getRange(row, 10);
    lCell.setValue(label).setBackground(bg)
         .setFontFamily("Arial").setFontSize(9).setFontWeight("bold")
         .setVerticalAlignment("middle").setHorizontalAlignment("left");
    addBorder(lCell);

    const vCell = sh.getRange(row, 11);
    vCell.setFormula(formula).setBackground(bg)
         .setFontColor(C.navy).setFontFamily("Arial").setFontSize(11).setFontWeight("bold")
         .setHorizontalAlignment("center").setVerticalAlignment("middle")
         .setNumberFormat(fmt);
    addBorder(vCell);
  });

  // ── Instructions Box ──
  sh.setRowHeight(11, 12);
  sh.setRowHeight(12, 120);
  const instrBox = sh.getRange(12, 2, 1, 7).merge();
  instrBox.setValue(
    "HOW TO USE THIS SHEET:\n" +
    "1. In column C, enter the tax year each $5,000 bucket was established (the year you first qualified and worked).\n" +
    "2. Column D auto-fills $5,000. Columns E–H calculate automatically from your Log sheet entries.\n" +
    "3. A bucket EXPIRES 5 years after its establishment year — watch the Status column closely!\n" +
    "4. You can have at most 5 buckets ($25,000 total lifetime). The SUMIF in column E automatically tallies how much you've used from each bucket based on your Log entries."
  ).setBackground(C.goldLight).setFontColor("#444444")
   .setFontFamily("Arial").setFontSize(9).setFontStyle("italic")
   .setVerticalAlignment("top").setWrap(true);
  addBorder(instrBox);
}

// ═══════════════════════════════════════════════════════════════
//  SHEET 4 — LOG
// ═══════════════════════════════════════════════════════════════
function buildLog(ss) {
  const sh = ss.insertSheet("Log", 3);
  sh.setTabColor(C.gold);
  sh.setHiddenGridlines(true);

  sh.setColumnWidth(1, 20);   // A margin
  sh.setColumnWidth(2, 120);  // B tax year
  sh.setColumnWidth(3, 180);  // C amount claimed
  sh.setColumnWidth(4, 180);  // D bucket year drawn (SUMIF key)
  sh.setColumnWidth(5, 180);  // E OK tax liability
  sh.setColumnWidth(6, 300);  // F notes
  sh.setColumnWidth(7, 20);   // G margin

  // ── Title ──
  sh.setRowHeight(1, 10);
  sh.setRowHeight(2, 36);
  const title = sh.getRange(2, 2, 1, 5).merge();
  title.setValue("📝  Annual Credit Usage Log — What You Claimed Each Tax Year")
       .setBackground(C.navy).setFontColor(C.white)
       .setFontFamily("Arial").setFontSize(14).setFontWeight("bold")
       .setHorizontalAlignment("center").setVerticalAlignment("middle");
  addBorder(title);

  sh.setRowHeight(3, 18);
  const sub = sh.getRange(3, 2, 1, 5).merge();
  sub.setValue("Add one row per tax year you claim the credit. All blue cells are manual inputs. This feeds the Buckets sheet automatically.")
     .setBackground(C.sky).setFontColor("#444444")
     .setFontFamily("Arial").setFontSize(9).setFontStyle("italic")
     .setHorizontalAlignment("center").setVerticalAlignment("middle");
  addBorder(sub);

  // ── Column Headers ──
  sh.setRowHeight(4, 36);
  const headers = [
    "Tax Year\nFiled",
    "Amount Claimed\non Form 511-CR ($)",
    "Bucket Year\nDrawn From\n(must match Buckets col C)",
    "Oklahoma Tax\nLiability That Year ($)",
    "Notes\n(e.g. where to find on return)"
  ];
  headers.forEach((h, i) => {
    const cell = sh.getRange(4, 2 + i);
    cell.setValue(h).setBackground(C.navyLight).setFontColor(C.white)
        .setFontFamily("Arial").setFontSize(9).setFontWeight("bold")
        .setHorizontalAlignment("center").setVerticalAlignment("middle").setWrap(true);
    addBorder(cell);
  });

  // ── 10 Input Rows ──
  for (let i = 0; i < 10; i++) {
    const row = 5 + i;
    sh.setRowHeight(row, 26);
    const bg = i % 2 === 0 ? C.white : C.sky;

    for (let col = 2; col <= 6; col++) {
      const cell = sh.getRange(row, col);
      cell.setBackground(C.goldLight).setFontColor(C.inputBlue)
          .setFontFamily("Arial").setFontSize(11).setFontWeight("bold")
          .setHorizontalAlignment("center").setVerticalAlignment("middle");
      addBorder(cell);
    }
    sh.getRange(row, 2).setNumberFormat("0");
    sh.getRange(row, 3).setNumberFormat("$#,##0");
    sh.getRange(row, 4).setNumberFormat("0");
    sh.getRange(row, 5).setNumberFormat("$#,##0");
  }

  // ── Instructions Box ──
  sh.setRowHeight(16, 12);
  sh.setRowHeight(17, 160);
  const instrBox = sh.getRange(17, 2, 1, 5).merge();
  instrBox.setValue(
    "HOW TO FILL IN THIS LOG:\n\n" +
    "• Column B (Tax Year Filed): The year you are filing (e.g., 2023, 2024, 2025).\n\n" +
    "• Column C (Amount Claimed): The total credit you claimed on Form 511-CR for that year. Find this on your filed Oklahoma return.\n\n" +
    "• Column D (Bucket Year Drawn From): Enter the tax year the bucket was established — this MUST exactly match a year you entered in the Buckets sheet column C. This is how the SUMIF formula knows which bucket to deduct from. If you drew from multiple buckets in one year, add two rows for that tax year.\n\n" +
    "• Column E (OK Tax Liability): Your total Oklahoma income tax liability for that year. Helpful to track whether you fully absorbed the credit or have a carryover.\n\n" +
    "• Column F (Notes): Anything useful — e.g., 'Form 511-CR line 33, found on page 2 of OK return.'"
  ).setBackground(C.goldLight).setFontColor("#444444")
   .setFontFamily("Arial").setFontSize(9).setFontStyle("italic")
   .setVerticalAlignment("top").setWrap(true);
  addBorder(instrBox);
}
