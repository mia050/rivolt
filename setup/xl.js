/* Rivolt setup: Excel templates, built in the browser with ExcelJS. */
(function (g) {
  var L = {
    level: ["Managing Partner", "Partner", "Manager", "Senior", "Junior", "Trainee", "Client manager", "Secretary / front desk", "Office manager", "Accounts", "Other"],
    yn: ["Yes", "No"],
    ynp: ["Yes", "No", "Partly"],
    ctype: ["Individual", "Sole trader", "Partnership", "Private company", "Public company", "NGO / trust", "Church / association", "Government / parastatal", "Other"],
    status: ["Active", "Dormant", "Prospect", "Left"],
    month: ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"],
    fee: ["Fixed monthly", "Fixed annual", "Per job", "Hourly", "Mix"],
    risk: ["Low", "Medium", "High"],
    lang: ["English", "Chinyanja", "Bemba", "Tonga", "Lozi", "Chinese", "Hindi", "Arabic", "French", "Portuguese", "Other"],
    app: ["Yes", "No", "Later"],
    obl: ["VAT return", "PAYE", "NAPSA", "NHIMA", "Withholding tax", "Turnover tax", "Provisional income tax", "Annual income tax return", "PACRA annual return", "Skills development levy", "Property transfer tax", "Mineral royalty", "Audit", "Management accounts", "Annual financial statements", "Payroll", "Bookkeeping", "Other"],
    freq: ["Monthly", "Quarterly", "Twice a year", "Annually", "Once"],
    wstat: ["Not started", "Waiting for client", "In progress", "In review", "Ready to file", "Filed", "On hold"],
    wtype: ["VAT", "PAYE / payroll", "Income tax", "Turnover tax", "Audit", "Financial statements", "Bookkeeping", "PACRA / secretarial", "ZRA letter / objection", "Forensic review", "Advisory", "Other"]
  };

  var T = [
    {
      file: "01 Rivolt - Team and users.xlsx",
      title: "Team and users",
      purpose: "Everyone at Rivolt who will sign in to The Rivolt Practice, one person per row.",
      who: "Office manager or secretary, checked by the Managing Partner.",
      cols: [
        ["Full name", 24], ["Job title", 22], ["Level", 20, "level"], ["Email for sign-in", 30], ["Mobile / WhatsApp", 18],
        ["Office", 14], ["Reports to", 22], ["Can approve returns", 14, "yn"], ["Can sign off audits", 14, "yn"],
        ["Can see fees and firm money", 16, "yn"], ["Clients they manage (client codes)", 30], ["Languages spoken", 22], ["Start date", 13], ["Notes", 30]
      ],
      ex: ["Example: Grace Banda", "Audit manager", "Manager", "grace.banda@rivolt.co.zm", "+260 97 000 0000", "Woodlands", "A. Mulonda", "Yes", "No", "No", "RIV-0003, RIV-0012", "English, Bemba", "2023-02-01", "Delete this example row"]
    },
    {
      file: "02 Rivolt - Client master list.xlsx",
      title: "Client master list",
      purpose: "Every client Rivolt serves, one client per row. Each row becomes a client file in the system.",
      who: "Client managers, each for their own clients, collected by the office manager.",
      cols: [
        ["Client code", 12], ["Client legal name", 30], ["Trading name", 22], ["Client type", 20, "ctype"], ["TPIN", 14], ["PACRA registration no.", 18],
        ["VAT registered", 11, "yn"], ["VAT no.", 14], ["Sector", 20], ["Financial year end", 14, "month"], ["Status", 12, "status"],
        ["Responsible partner", 20], ["Client manager", 20], ["Contact person", 22], ["Contact role", 16], ["Mobile / WhatsApp", 18], ["Email", 28],
        ["Preferred language", 15, "lang"], ["Physical address", 30], ["Services (comma separated)", 34], ["Fee type", 14, "fee"], ["Fee amount (ZMW)", 14],
        ["Client since (year)", 12], ["Risk rating", 11, "risk"], ["KYC complete", 11, "ynp"], ["Invite to My Rivolt", 13, "app"], ["Pilot client", 11, "yn"], ["Notes", 30]
      ],
      ex: ["RIV-0001", "Example Trading Limited", "Example Hardware", "Private company", "1000000000", "120200000000", "Yes", "1000000000", "Trading and retail", "December", "Active", "A. Mulonda", "Grace Banda", "John Phiri", "Finance manager", "+260 96 000 0000", "accounts@example.co.zm", "English", "Plot 1, Cairo Road, Lusaka", "VAT, PAYE, NAPSA, annual accounts, audit", "Fixed monthly", "4500", "2019", "Low", "Yes", "Yes", "Yes", "Delete this example row"]
    },
    {
      file: "03 Rivolt - Deadlines and obligations.xlsx",
      title: "Deadlines and obligations",
      purpose: "What Rivolt files or prepares for each client, and when. One row per client per obligation, so a client with VAT, PAYE and an audit has three rows.",
      who: "Client managers, checked by the responsible partner.",
      cols: [
        ["Client code", 12], ["Client name", 28], ["Obligation", 26, "obl"], ["Frequency", 14, "freq"], ["Due day or date", 18], ["Documents needed from client by", 22],
        ["Prepared by", 20], ["Reviewed by", 20], ["Last period done", 16], ["Notes", 34]
      ],
      ex: ["RIV-0001", "Example Trading Limited", "VAT return", "Monthly", "18th of next month", "10th of next month", "Grace Banda", "A. Mulonda", "November 2026", "Delete this example row"]
    },
    {
      file: "04 Rivolt - Open work.xlsx",
      title: "Open work",
      purpose: "Every job that is open today, so nothing is lost when the firm moves to the system.",
      who: "Each team member for their own work, collected by the office manager.",
      cols: [
        ["Client code", 12], ["Client name", 28], ["Job / matter", 30], ["Type", 20, "wtype"], ["Period", 14], ["Due date", 13], ["Assigned to", 20],
        ["Status", 18, "wstat"], ["Waiting for what", 28], ["ZRA reference (if any)", 20], ["Notes", 32]
      ],
      ex: ["RIV-0001", "Example Trading Limited", "Objection to 2024 income tax assessment", "ZRA letter / objection", "2024", "2027-01-15", "A. Mulonda", "Waiting for client", "Bank statements for March to June 2024", "ZRA/2026/000000", "Delete this example row"]
    }
  ];

  var NAVY = "FF0B1230", AMBER = "FFE3A53A", CREAM = "FFFBF1DC", FILL = "FFFFF8E6", GREY = "FF646A80";

  function build(ExcelJS, t) {
    var wb = new ExcelJS.Workbook();
    wb.creator = "MIA Technology";
    var how = wb.addWorksheet("How to fill", { properties: { tabColor: { argb: AMBER } }, views: [{ showGridLines: false }] });
    var data = wb.addWorksheet(t.title, { properties: { tabColor: { argb: NAVY } }, views: [{ state: "frozen", ySplit: 1, xSplit: 2 }] });
    var lists = wb.addWorksheet("Lists", { state: "hidden" });

    how.getColumn(1).width = 4; how.getColumn(2).width = 100;
    var r = 2;
    function line(text, font, h) { var c = how.getCell(r, 2); c.value = text; c.font = font; c.alignment = { wrapText: true, vertical: "top" }; if (h) how.getRow(r).height = h; r++; }
    line("RIVOLT  ·  " + t.title.toUpperCase(), { name: "Arial", size: 9, bold: true, color: { argb: "FFA8721A" } });
    line(t.title, { name: "Arial", size: 18, color: { argb: NAVY } }, 28);
    line(t.purpose, { name: "Arial", size: 11, color: { argb: "FF1B2033" } }, 32);
    line("Who fills it: " + t.who, { name: "Arial", size: 11, color: { argb: "FF1B2033" } }, 20);
    r++;
    line("How to fill it", { name: "Arial", size: 12, bold: true, color: { argb: NAVY } });
    [
      "1.  Open the tab '" + t.title + "'. Row 1 holds the headings. Do not change or move them.",
      "2.  Row 2 is an example in grey. Read it, then delete it or type over it.",
      "3.  Columns with a small arrow have a list. Pick from the list so the system can read the value.",
      "4.  Use the same client code everywhere (for example RIV-0001). If Rivolt has no codes yet, number the clients RIV-0001, RIV-0002 and so on in the client list, and we will keep them.",
      "5.  Leave a cell empty if you do not know. We will ask in Week 1. Do not guess.",
      "6.  Never type passwords or PINs into this file. Logins for ZRA TaxOnline, NAPSA or banks are set up later, directly and securely in the system.",
      "7.  Save the file with the same name and upload it to the folder '02 Excel lists' in the shared Google Drive folder."
    ].forEach(function (s) { line(s, { name: "Arial", size: 11, color: { argb: "FF1B2033" } }, 30); });
    r++;
    line("Prepared by MIA Technology for Rivolt Chartered Accountants. Confidential.", { name: "Arial", size: 9, italic: true, color: { argb: GREY } });

    var used = {};
    data.columns = t.cols.map(function (c) { return { header: c[0], width: c[1] }; });
    var head = data.getRow(1);
    head.height = 34;
    head.eachCell(function (cell) {
      cell.font = { name: "Arial", size: 10, bold: true, color: { argb: "FFFFFFFF" } };
      cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: NAVY } };
      cell.alignment = { wrapText: true, vertical: "middle" };
      cell.border = { bottom: { style: "medium", color: { argb: AMBER } } };
    });
    data.addRow(t.ex);
    data.getRow(2).eachCell(function (cell) { cell.font = { name: "Arial", size: 10, italic: true, color: { argb: "FF8A8FA3" } }; cell.fill = { type: "pattern", pattern: "solid", fgColor: { argb: CREAM } }; });
    var last = 501;
    for (var i = 3; i <= last; i++) {
      var row = data.getRow(i);
      for (var j = 1; j <= t.cols.length; j++) {
        var cl = row.getCell(j);
        cl.font = { name: "Arial", size: 10 };
        cl.fill = { type: "pattern", pattern: "solid", fgColor: { argb: FILL } };
        cl.border = { bottom: { style: "hair", color: { argb: "FFE4DED1" } }, right: { style: "hair", color: { argb: "FFE4DED1" } } };
        cl.numFmt = "@";
      }
    }
    var colIdx = 0;
    t.cols.forEach(function (c, k) {
      if (!c[2]) return;
      if (used[c[2]] === undefined) {
        colIdx++;
        used[c[2]] = colIdx;
        L[c[2]].forEach(function (v, n) { lists.getCell(n + 1, colIdx).value = v; });
      }
      var letter = lists.getColumn(used[c[2]]).letter;
      var ref = "Lists!$" + letter + "$1:$" + letter + "$" + L[c[2]].length;
      var dl = data.getColumn(k + 1).letter;
      data.dataValidations.add(dl + "2:" + dl + last, { type: "list", allowBlank: true, showErrorMessage: true, errorStyle: "warning", errorTitle: "Pick from the list", error: "Please pick a value from the list, or leave the cell empty.", formulae: [ref] });
    });
    data.autoFilter = { from: { row: 1, column: 1 }, to: { row: 1, column: t.cols.length } };
    return wb;
  }

  g.RIVOLT_XL = { templates: T, build: build };
})(typeof window !== "undefined" ? window : globalThis);
