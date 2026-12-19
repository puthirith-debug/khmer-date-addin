/* Khmer Date. © 2026 All-in-One. All rights reserved. See LICENSE.txt. */
/* global Office, Excel, Word, KhmerCalendar */
(function () {
  "use strict";

  var K = KhmerCalendar;
  var VERSION = "1.4.2";   // kept equal to package.json by npm test

  // ---------- Interface language (the inserted dates are always Khmer) ----------
  // Khmer strings of static elements come from taskpane.html (data-i18n); the rest are here.
  var STRINGS = {
    km: {
      fmt_lunarFull: "ចន្ទគតិ (ពេញ)", fmt_lunarShort: "ចន្ទគតិ (ខ្លី)", fmt_solarFull: "សុរិយគតិ (ពេញ)",
      fmt_solarShort: "សុរិយគតិ (ខ្លី)", fmt_numeric: "លេខ (ថ្ងៃ/ខែ/ឆ្នាំ)", fmt_official: "លិខិតរដ្ឋបាល (២ បន្ទាត់)",
      insert: "បញ្ចូល", insertNeedsOffice: "បើកក្នុង Word, Excel ឬ PowerPoint ដើម្បីបញ្ចូល",
      inserted: "បានបញ្ចូលរួចរាល់ ✓", insertedAuto: "បានបញ្ចូល ✓ (នឹងប្ដូរទៅថ្ងៃថ្មីដោយស្វ័យប្រវត្តិ)",
      insertFailed: "មិនអាចបញ្ចូលបាន៖ ", error: "កំហុស៖ ", ccTitle: "កាលបរិច្ឆេទខ្មែរ (ប្ដូរស្វ័យប្រវត្តិ)",
      refreshed: "បានធ្វើបច្ចុប្បន្នភាព {n} កន្លែង ✓", noAuto: "មិនមានកាលបរិច្ឆេទស្វ័យប្រវត្តិក្នុងឯកសារនេះទេ",
      converted: "បានបម្លែង {n} ក្រឡា", skipped: " (រំលង {n})",
      notDayOff: " (មិនឈប់)", dayOfMonth: "ទី{n}",
      yearRange: "ឆ្នាំត្រូវនៅចន្លោះ ១៨០០–២២៩៩",
      notFound: "រកមិនឃើញក្នុងឆ្នាំនេះ (ខែនេះអាចមិនមាន ឬថ្ងៃ ១៥រោច មិនមានក្នុងខែ ២៩ ថ្ងៃ)",
      version: "កំណែ {n}", holUpdated: "ថ្ងៃឈប់សម្រាក៖ {n}", monthInserted: "បានបញ្ចូលប្រតិទិនខែ ✓",
      select: "ជ្រើស", connected: "ភ្ជាប់ជាមួយ {host}", preview: "របៀបមើលសាកល្បង (មិនមែនក្នុង Office)"
    },
    en: {
      title: "Khmer Date", connecting: "Connecting to Office…", pickDate: "Choose a date", today: "Today",
      khmerDigits: "Use Khmer digits (០១២៣)", settings: "Settings", place: "Place in the official letter heading",
      font: "Font when inserting (Word)", fontNone: "No change (keep the current font)",
      auto: "Today: update automatically (letter templates)",
      autoHelp: "Dates inserted while this is ticked change to the current date when the document opens or when you press “Refresh”.",
      refresh: "Refresh the dates in this document", formats: "Date formats",
      formatsHelp: "Press “Insert” to put the text at the cursor or selection.",
      excelTitle: "Convert Excel cells",
      excelHelp: "Select cells that contain dates, then press the button. The results are written in the next column.",
      convert: "Convert", prevMonth: "Previous month", nextMonth: "Next month",
      legendSil: "Sil (holy) days: 8 and 15 waxing, 8 and 14/15 waning", legendHol: "Public holiday",
      lookupTitle: "Find a date from the lunar calendar",
      lookupHelp: "For example: which day is the 15th waxing day of Pisakh in 2027?",
      lkDay: "Day", lkPhase: "Waxing or waning", waxing: "Waxing (កើត)", waning: "Waning (រោច)",
      lkMonth: "Month", lkYear: "Year", find: "Find",
      fmt_lunarFull: "Lunar (full)", fmt_lunarShort: "Lunar (short)", fmt_solarFull: "Solar (full)",
      fmt_solarShort: "Solar (short)", fmt_numeric: "Numeric (day/month/year)", fmt_official: "Official letter (2 lines)",
      insert: "Insert", insertNeedsOffice: "Open in Word, Excel or PowerPoint to insert",
      inserted: "Inserted ✓", insertedAuto: "Inserted ✓ (it will change to the current date automatically)",
      insertFailed: "Could not insert: ", error: "Error: ", ccTitle: "Khmer date (updates automatically)",
      refreshed: "Updated {n} date(s) ✓", noAuto: "This document has no automatically updating dates",
      converted: "Converted {n} cell(s)", skipped: " ({n} skipped)",
      notDayOff: " (not a day off)", dayOfMonth: "{n}",
      yearRange: "The year must be between 1800 and 2299",
      notFound: "Not found in this year (the month may not occur, or a 29-day month has no 15th waning day)",
      version: "Version {n}", holUpdated: "Holidays: {n}", aboutTitle: "About",
      insertMonth: "Insert this month as a calendar", monthInserted: "Month calendar inserted ✓",
      aboutDesc: "Khmer lunar and solar dates for Word, Excel and PowerPoint.",
      aboutMethod: "Lunar dates use the traditional method (Horakun, Avaman, Bodithey) for the years 1800–2300.",
      aboutDev: "Developer: All-in-One", aboutSite: "Website", aboutSupport: "Support", aboutPrivacy: "Privacy",
      aboutCopy: "© 2026 All-in-One. All rights reserved.", aboutLicense: "Licence",
      autoConvert: "Turn typed dates into full lunar dates",
      autoConvertHelp: "Type a date as day/month/year, like 18/12/2026 or ១៨/១២/២០២៦, then press Space or Enter (in Excel, Enter). Works while this Khmer Date pane is open.",
      select: "Select", connected: "Connected to {host}", preview: "Preview mode (not inside Office)"
    }
  };
  var LUNAR_EN = ["Migasir", "Bos", "Meak", "Phalkun", "Chetr", "Pisakh", "Jesth", "Asadh", "Srap",
    "Photrobot", "Assoch", "Kadeuk", "Pathamasadh (1st Asadh)", "Tutiyasadh (2nd Asadh)"];
  var PROVINCES_EN = ["Phnom Penh", "Banteay Meanchey", "Battambang", "Kampong Cham", "Kampong Chhnang",
    "Kampong Speu", "Kampong Thom", "Kampot", "Kandal", "Kep", "Koh Kong", "Kratie", "Mondulkiri",
    "Oddar Meanchey", "Pailin", "Preah Sihanouk", "Preah Vihear", "Pursat", "Prey Veng", "Ratanakiri",
    "Siem Reap", "Stung Treng", "Svay Rieng", "Takeo", "Tbong Khmum"];
  var HOLIDAYS_EN = {
    "ទិវាចូលឆ្នាំសកល": "International New Year's Day",
    "ទិវាជ័យជម្នះលើរបបប្រល័យពូជសាសន៍": "Victory over Genocide Day",
    "ទិវាអន្តរជាតិនារី": "International Women's Day",
    "ទិវាពលកម្មអន្តរជាតិ": "International Labour Day",
    "ព្រះរាជពិធីបុណ្យចម្រើនព្រះជន្ម ព្រះមហាក្សត្រ": "King's Birthday",
    "ព្រះរាជពិធីបុណ្យចម្រើនព្រះជន្ម សម្តេចព្រះមហាក្សត្រី": "Queen Mother's Birthday",
    "ទិវាប្រកាសរដ្ឋធម្មនុញ្ញ": "Constitution Day",
    "ទិវាប្រារព្ធពិធីគោរពព្រះវិញ្ញាណក្ខន្ធ ព្រះបរមរតនកោដ្ឋ": "Commemoration Day of King Father Norodom Sihanouk",
    "ព្រះរាជពិធីគ្រងព្រះបរមរាជសម្បត្តិ": "Coronation Day of King Norodom Sihamoni",
    "ពិធីបុណ្យឯករាជ្យជាតិ": "Independence Day",
    "ពិធីបុណ្យចូលឆ្នាំខ្មែរ (មហាសង្ក្រាន្ត)": "Khmer New Year (Moha Sangkran)",
    "ពិធីបុណ្យចូលឆ្នាំខ្មែរ (វារៈវ័នបត)": "Khmer New Year (Vearak Vanabat)",
    "ពិធីបុណ្យចូលឆ្នាំខ្មែរ (ឡើងស័ក)": "Khmer New Year (Leung Sak)",
    "មាឃបូជា": "Meak Bochea",
    "ពិធីបុណ្យវិសាខបូជា": "Visak Bochea",
    "ព្រះរាជពិធីច្រត់ព្រះនង្គ័ល": "Royal Ploughing Ceremony",
    "ពិធីបុណ្យភ្ជុំបិណ្ឌ": "Pchum Ben",
    "ព្រះរាជពិធីបុណ្យអុំទូក បណ្ដែតប្រទីប អកអំបុក សំពះព្រះខែ": "Water Festival"
  };
  var lang = "km";
  function t(key, n) {
    var v = STRINGS[lang][key];
    if (v === undefined) v = STRINGS.km[key];
    if (v === undefined) v = key;
    return n === undefined ? v : v.replace("{n}", lang === "km" ? K.toKhmerDigits(n) : n).replace("{host}", n);
  }
  function num(n) { return lang === "km" ? K.toKhmerDigits(n) : String(n); }
  function holidayName(name) { return lang === "en" ? (HOLIDAYS_EN[name] || name) : name; }
  function placeLabel(i) { return lang === "en" ? PROVINCES_EN[i] + " (" + K.PROVINCES[i] + ")" : K.PROVINCES[i]; }
  function lunarMonthLabel(i) { return lang === "en" ? LUNAR_EN[i] + " (" + K.LUNAR_MONTHS[i] + ")" : "ខែ" + K.LUNAR_MONTHS[i]; }
  function enDate(d, weekday) {
    var o = { day: "numeric", month: "long", year: "numeric" };
    if (weekday) o.weekday = "long";
    return d.toLocaleDateString("en-GB", o);
  }

  var state = { date: startOfDay(new Date()), viewYear: 0, viewMonth: 0, host: null };
  var $ = function (id) { return document.getElementById(id); };

  function startOfDay(d) { return new Date(d.getFullYear(), d.getMonth(), d.getDate()); }
  function sameDay(a, b) {
    return a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth() && a.getDate() === b.getDate();
  }
  function isoDate(d) {
    var p = function (n) { return (n < 10 ? "0" : "") + n; };
    return d.getFullYear() + "-" + p(d.getMonth() + 1) + "-" + p(d.getDate());
  }
  function useKhmerDigits() { return $("khmerDigits").checked; }

  // ---------- Settings (kept in this browser profile) ----------
  var settings = { place: 0, font: "", auto: false, lang: "", autoConvert: false };
  try { var saved = JSON.parse(localStorage.getItem("khmerDate.settings") || "{}"); for (var key in saved) settings[key] = saved[key]; } catch (e) { /* ignore */ }
  function saveSettings() { try { localStorage.setItem("khmerDate.settings", JSON.stringify(settings)); } catch (e) { /* ignore */ } }
  function fmtOptions(placeIndex) { return { place: K.PROVINCES[placeIndex === undefined ? settings.place : placeIndex] || K.PROVINCES[0] }; }
  function formatDate(date, key, kd, placeIndex) { return K.format(date, key, kd, fmtOptions(placeIndex)); }

  function setStatus(msg, isError) {
    var s = $("status");
    s.textContent = msg || "";
    s.className = "status" + (isError ? " error" : "");
  }

  // ---------- Formats list ----------
  function renderFormats() {
    var list = $("formatList");
    list.innerHTML = "";
    K.formats.forEach(function (key) {
      var text = formatDate(state.date, key, useKhmerDigits());
      var li = document.createElement("li");
      var info = document.createElement("div");
      info.innerHTML = '<span class="label"></span><span class="text"></span>';
      info.querySelector(".label").textContent = t("fmt_" + key);
      info.querySelector(".text").textContent = text;
      var btn = document.createElement("button");
      btn.type = "button";
      btn.textContent = t("insert");
      btn.disabled = !state.host;
      btn.title = state.host ? "" : t("insertNeedsOffice");
      btn.addEventListener("click", function () { insertText(text, key); });
      li.appendChild(info);
      li.appendChild(btn);
      list.appendChild(li);
    });
  }

  var AUTO_TAG = "KhmerDate";
  function insertText(text, key) {
    if (!state.host) return;
    if (state.host === "Word" && window.Word && Office.context.requirements.isSetSupported("WordApi", "1.1")) {
      return insertWord(text, key);
    }
    // Excel cells and PowerPoint text boxes take the text as-is.
    Office.context.document.setSelectedDataAsync(text, { coercionType: Office.CoercionType.Text }, function (res) {
      if (res.status === Office.AsyncResultStatus.Succeeded) setStatus(t("inserted"));
      else setStatus(t("insertFailed") + res.error.message, true);
    });
  }

  // Text as a minimal Word package whose runs carry the font for Latin and complex-script (Khmer) text.
  function khmerOoxml(text, font) {
    var esc = function (v) { return String(v).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;"); };
    var f = esc(font);
    var paras = String(text).split("\n").map(function (line) {
      return '<w:p><w:r><w:rPr><w:rFonts w:ascii="' + f + '" w:hAnsi="' + f + '" w:cs="' + f + '"/></w:rPr>' +
        '<w:t xml:space="preserve">' + esc(line) + "</w:t></w:r></w:p>";
    }).join("");
    return wordPackage(paras);
  }
  function wordPackage(body) {
    return '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">' +
      '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData>' +
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      "</Relationships></pkg:xmlData></pkg:part>" +
      '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' + body +
      "</w:body></w:document></pkg:xmlData></pkg:part></pkg:package>";
  }

  // ---------- month calendar (Word table, Excel sheet) ----------
  var MONTH_EN = ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
  var WEEK_EN = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
  function monthData() {
    var m = K.month(state.viewYear, state.viewMonth, useKhmerDigits());
    if (lang === "en") m.title = MONTH_EN[state.viewMonth] + " " + state.viewYear;
    m.weekdays = lang === "en" ? WEEK_EN : K.WEEKDAYS;
    return m;
  }
  function insertMonth() {
    var m = monthData();
    var done = function () { setStatus(t("monthInserted")); };
    var fail = function (e) { setStatus(t("insertFailed") + e.message, true); };
    if (state.host === "Word") {
      Word.run(function (ctx) {
        ctx.document.getSelection().insertOoxml(monthOoxml(m, settings.font), "Replace");
        return ctx.sync();
      }).then(done).catch(fail);
    } else if (state.host === "Excel") {
      monthSheet(m).then(done).catch(fail);
    }
  }
  // Word table: title row, weekday row, then the weeks (day number, lunar day, holiday), like the offline add-in.
  function monthOoxml(m, font) {
    var esc = function (v) { return String(v).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;"); };
    var fonts = font ? '<w:rFonts w:ascii="' + esc(font) + '" w:hAnsi="' + esc(font) + '" w:cs="' + esc(font) + '"/>' : "";
    var run = function (text, size, bold, color) {
      return "<w:r><w:rPr>" + fonts + (bold ? "<w:b/><w:bCs/>" : "") + (color ? '<w:color w:val="' + color + '"/>' : "") +
        '<w:sz w:val="' + size + '"/><w:szCs w:val="' + size + '"/></w:rPr><w:t xml:space="preserve">' + esc(text) + "</w:t></w:r>";
    };
    var para = function (runs, center) {
      return "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\"/>" + (center ? '<w:jc w:val="center"/>' : "") + "</w:pPr>" + runs + "</w:p>";
    };
    var cell = function (content, opts) {
      opts = opts || {};
      return "<w:tc><w:tcPr>" + (opts.span ? '<w:gridSpan w:val="' + opts.span + '"/>' : '<w:tcW w:w="714" w:type="pct"/>') +
        (opts.fill ? '<w:shd w:val="clear" w:color="auto" w:fill="' + opts.fill + '"/>' : "") + "</w:tcPr>" + (content || para("")) + "</w:tc>";
    };
    var RED = "C02020", ORANGE = "C2410C", GREY = "555555";
    var rows = [];
    rows.push("<w:tr>" + cell(para(run(m.title, 36, true), true) + para(run(m.subtitle, 20, false, GREY), true), { span: 7 }) + "</w:tr>");
    rows.push("<w:tr>" + m.weekdays.map(function (w, i) { return cell(para(run(w, 18, true, i === 0 ? RED : null), true), { fill: "E7E6E6" }); }).join("") + "</w:tr>");
    var today = startOfDay(new Date());
    m.weeks.forEach(function (week) {
      rows.push('<w:tr><w:trPr><w:trHeight w:val="1120" w:hRule="atLeast"/></w:trPr>' + week.map(function (c) {
        if (!c) return cell();
        var red = c.sunday || c.dayOff;
        var body = para(run(c.day, 32, true, red ? RED : null)) + para(run(c.lunar, 16, c.sil, c.sil ? ORANGE : GREY)) +
          (c.holidays.length ? para(run(c.holidays.map(holidayName).join(", "), 14, false, RED)) : "");
        return cell(body, { fill: sameDay(c.date, today) ? "FFF4C2" : null });
      }).join("") + "</w:tr>");
    });
    var border = function (side) { return "<w:" + side + ' w:val="single" w:sz="4" w:space="0" w:color="A6A6A6"/>'; };
    var tbl = '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/><w:tblBorders>' +
      ["top", "left", "bottom", "right", "insideH", "insideV"].map(border).join("") +
      '</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>' + new Array(8).join('<w:gridCol w:w="1400"/>') +
      "</w:tblGrid>" + rows.join("") + "</w:tbl>";
    return wordPackage(tbl + "<w:p/>");
  }
  // Excel: a new sheet "ធ្នូ ២០២៦" laid out for printing on one landscape page.
  function monthSheet(m) {
    return Excel.run(function (ctx) {
      var sheets = ctx.workbook.worksheets;
      sheets.load("items/name");
      return ctx.sync().then(function () {
        var base = m.title.replace(/^ខែ/, "").replace(" ឆ្នាំ", " "), name = base, k = 2;
        var taken = sheets.items.map(function (s) { return s.name; });
        while (taken.indexOf(name) >= 0) name = base + " (" + (k++) + ")";
        var ws = sheets.add(name);
        ws.showGridlines = false;
        var all = ws.getRange("B2:H" + (3 + m.weeks.length));
        if (settings.font) all.format.font.name = settings.font;
        all.format.wrapText = true;
        all.format.columnWidth = 105;
        var title = ws.getRange("B2:H2");
        title.merge();
        title.values = [[m.title + "\n" + m.subtitle, "", "", "", "", "", ""]];
        title.format.horizontalAlignment = "Center"; title.format.verticalAlignment = "Center";
        title.format.font.size = 14; title.format.font.bold = true; title.format.rowHeight = 50;
        var head = ws.getRange("B3:H3");
        head.values = [m.weekdays.slice()];
        head.format.fill.color = "#E7E6E6"; head.format.font.bold = true; head.format.horizontalAlignment = "Center";
        ws.getRange("B3").format.font.color = "#C02020";
        var today = startOfDay(new Date());
        m.weeks.forEach(function (week, r) {
          var row = ws.getRange("B" + (4 + r) + ":H" + (4 + r));
          row.values = [week.map(function (c) {
            return c ? c.day + "\n" + c.lunar + (c.holidays.length ? "\n" + c.holidays.map(holidayName).join(", ") : "") : "";
          })];
          row.format.rowHeight = 80; row.format.verticalAlignment = "Top";
          week.forEach(function (c, i) {
            if (!c) return;
            var x = row.getCell(0, i);
            if (c.sunday || c.dayOff) x.format.font.color = "#C02020";
            else if (c.sil) x.format.font.color = "#C2410C";
            if (sameDay(c.date, today)) x.format.fill.color = "#FFF4C2";
          });
        });
        ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight", "InsideHorizontal", "InsideVertical"].forEach(function (e) {
          all.format.borders.getItem(e).style = "Continuous";
          all.format.borders.getItem(e).color = "#A6A6A6";
        });
        if (Office.context.requirements.isSetSupported("ExcelApi", "1.9")) {
          ws.pageLayout.orientation = "Landscape";
          ws.pageLayout.setPrintArea(all);
          ws.pageLayout.zoom = { horizontalFitToPages: 1, verticalFitToPages: 1 };
        }
        ws.activate();
        return ctx.sync();
      });
    });
  }

  // Word: set the chosen Khmer font, and wrap "today" in a tagged content control when auto-update is on.
  function insertWord(text, key) {
    var auto = settings.auto && sameDay(state.date, new Date());
    Word.run(function (ctx) {
      var sel = ctx.document.getSelection();
      // Khmer is a "complex script" in Word: font.name alone does not reach it. OOXML sets w:cs as well.
      var range = settings.font && Office.context.requirements.isSetSupported("WordApi", "1.2")
        ? sel.insertOoxml(khmerOoxml(text, settings.font), "Replace")
        : sel.insertText(text, "Replace");
      if (auto) {
        var cc = range.insertContentControl();
        cc.tag = [AUTO_TAG, key, useKhmerDigits() ? 1 : 0, settings.place].join("|");
        cc.title = t("ccTitle");
        cc.appearance = "BoundingBox";
        // open this pane with the document next time, so the date is refreshed on open
        Office.context.document.settings.set("Office.AutoShowTaskpaneWithDocument", true);
        Office.context.document.settings.saveAsync();
      }
      // insertOoxml leaves the cursor before the text: put it after, so the next insert follows on
      if (Office.context.requirements.isSetSupported("WordApi", "1.3")) (auto ? cc : range).getRange("After").select();
      else range.select("End");
      return ctx.sync();
    }).then(function () {
      setStatus(auto ? t("insertedAuto") : t("inserted"));
    }).catch(function (e) { setStatus(t("insertFailed") + e.message, true); });
  }

  // Rewrites every auto-update Khmer date in the document with today's date.
  function refreshWordDates(quiet) {
    if (state.host !== "Word" || !window.Word) return;
    Word.run(function (ctx) {
      var ccs = ctx.document.contentControls;
      ccs.load("items/tag");
      return ctx.sync().then(function () {
        var n = 0, today = startOfDay(new Date());
        ccs.items.forEach(function (cc) {
          var p = (cc.tag || "").split("|");
          if (p[0] !== AUTO_TAG) return;
          var text = formatDate(today, p[1], p[2] !== "0", +p[3] || 0);
          cc.insertText(text, "Replace");
          n++;
        });
        return ctx.sync().then(function () {
          if (!quiet || n) setStatus(n ? t("refreshed", n) : t("noAuto"));
        });
      });
    }).catch(function (e) { if (!quiet) setStatus(t("error") + e.message, true); });
  }

  // ---------- Excel: convert selected date cells ----------
  function excelSerialToDate(serial) {
    var ms = Math.round((serial - 25569) * 86400000); // 25569 = 1970-01-01
    var u = new Date(ms);
    return new Date(u.getUTCFullYear(), u.getUTCMonth(), u.getUTCDate());
  }

  function convertCells() {
    var fmt = $("excelFormat").value;
    var kd = useKhmerDigits();
    Excel.run(function (ctx) {
      var range = ctx.workbook.getSelectedRange();
      range.load(["values", "columnCount", "rowCount"]);
      return ctx.sync().then(function () {
        var skipped = 0;
        var out = range.values.map(function (row) {
          return row.map(function (v) {
            var d = null;
            if (typeof v === "number" && v > 0) d = excelSerialToDate(v);
            else if (typeof v === "string" && v.trim()) {
              var t = Date.parse(v.trim());
              if (!isNaN(t)) d = startOfDay(new Date(t));
            }
            if (!d) { if (v !== "") skipped++; return ""; }
            try { return formatDate(d, fmt, kd); } catch (e) { skipped++; return ""; }
          });
        });
        var target = range.getOffsetRange(0, range.columnCount);
        target.values = out;
        target.format.autofitColumns();
        return ctx.sync().then(function () {
          setStatus(t("converted", range.rowCount * range.columnCount - skipped) + (skipped ? t("skipped", skipped) : ""));
        });
      });
    }).catch(function (e) { setStatus(t("error") + e.message, true); });
  }

  // ---------- Auto-convert: a date typed with digits becomes the full lunar date ----------
  // Excel: a cell that is a date when it is entered. Word and PowerPoint: the date just before the cursor once
  // the next character (a space, a comma...) is typed, or a paragraph that ends with a date when Enter is pressed.
  // Works while this pane is open. A date put back with Undo is left as it is.
  var autoConv = { on: false, handler: null, busy: false, done: {} };
  function autoSupported() {
    var has = function (set, v) {
      try { return !!(Office.context.requirements && Office.context.requirements.isSetSupported(set, v)); } catch (e) { return false; }
    };
    if (state.host === "Excel") return !!window.Excel && has("ExcelApi", "1.9");
    if (state.host === "Word") return !!window.Word && has("WordApi", "1.6");
    if (state.host === "PowerPoint") return !!window.PowerPoint && has("PowerPointApi", "1.5");
    return false;
  }
  function lunarText(d) { return formatDate(d, "lunarFull", useKhmerDigits()); }
  // A date typed again after Undo has the same place and text: convert it only once.
  function firstTime(key) {
    if (autoConv.done[key]) return false;
    autoConv.done[key] = true;
    return true;
  }
  function setAutoConvert(on) {
    if (on === autoConv.on) return Promise.resolve();
    autoConv.on = on;
    var p;
    if (state.host === "Excel") {
      p = on ? Excel.run(function (ctx) { autoConv.handler = ctx.workbook.worksheets.onChanged.add(excelChanged); return ctx.sync(); })
        : Excel.run(autoConv.handler.context, function (ctx) { autoConv.handler.remove(); return ctx.sync(); });
    } else if (state.host === "Word") {
      p = on ? Word.run(function (ctx) { autoConv.handler = ctx.document.onParagraphChanged.add(wordChanged); return ctx.sync(); })
        : Word.run(autoConv.handler.context, function (ctx) { autoConv.handler.remove(); return ctx.sync(); });
    } else {
      p = new Promise(function (resolve, reject) {
        var done = function (r) { if (r.status === Office.AsyncResultStatus.Failed) reject(r.error); else resolve(); };
        if (on) Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, pptChanged, done);
        else Office.context.document.removeHandlerAsync(Office.EventType.DocumentSelectionChanged, { handler: pptChanged }, done);
      });
    }
    return p.catch(function (e) { autoConv.on = !on; $("autoConvert").checked = autoConv.on; setStatus(t("error") + e.message, true); });
  }
  // Excel: number format of a date (not a time or a plain number).
  function isDateFormat(f) { return /[dy]/i.test(String(f || "").replace(/"[^"]*"|\[[^\]]*\]|\\./g, "")); }
  function excelChanged(e) {
    if ((e.source && e.source !== "Local") || (e.changeType && e.changeType !== "RangeEdited")) return;
    return Excel.run(function (ctx) {
      var range = ctx.workbook.worksheets.getItem(e.worksheetId).getRange(e.address);
      range.load(["values", "formulas", "numberFormat", "rowCount", "columnCount"]);
      return ctx.sync().then(function () {
        if (range.rowCount * range.columnCount > 5000) return;
        var n = 0;
        range.values.forEach(function (row, i) {
          row.forEach(function (v, j) {
            var f = range.formulas[i][j], d = null;
            if (typeof f === "string" && f.charAt(0) === "=") return;
            if (typeof v === "number" && v >= 1 && v % 1 === 0 && isDateFormat(range.numberFormat[i][j])) d = excelSerialToDate(v);
            else if (typeof v === "string") d = K.parseDate(v);
            if (!d) return;
            range.getCell(i, j).values = [[lunarText(d)]];
            n++;
          });
        });
        if (n) return ctx.sync();
      });
    }).catch(function (err) { console.warn("Khmer Date auto-convert:", err); });
  }
  // Word: the paragraphs typed in; the text before the cursor, or the whole paragraph the cursor has left.
  function wordChanged(e) {
    if (autoConv.busy || (e.source && e.source !== "Local")) return;
    var ids = (e.uniqueLocalIds || []).slice(0, 3);
    if (!ids.length) return;
    autoConv.busy = true;
    return Word.run(function (ctx) {
      var sel = ctx.document.getSelection();
      var items = ids.map(function (id) {
        var p = ctx.document.getParagraphByUniqueLocalIdOrNullObject ? ctx.document.getParagraphByUniqueLocalIdOrNullObject(id) : ctx.document.getParagraphByUniqueLocalId(id);
        p.load("text,isNullObject");
        return { id: id, p: p, where: sel.compareLocationWith(p.getRange("Whole")) };
      });
      return ctx.sync().then(function () {
        items = items.filter(function (it) { return !it.p.isNullObject; });
        items.forEach(function (it) {
          it.inside = /^(Inside|InsideStart|InsideEnd|Equal)$/.test(it.where.value);
          if (it.inside) { it.before = it.p.getRange("Start").expandTo(sel.getRange("Start")); it.before.load("text"); }
        });
        return ctx.sync();
      }).then(function () {
        var jobs = [];
        items.forEach(function (it) {
          var text = it.inside ? it.before.text : it.p.text;
          var m = K.typedDate(text, it.inside);
          if (!m || !firstTime(it.id + "|" + m.index + "|" + m.text)) return;
          var nth = text.slice(0, m.index).split(m.text).length - 1;
          var found = it.p.search(m.text, { matchCase: true });
          found.load("items");
          jobs.push({ found: found, nth: nth, date: m.date });
        });
        if (!jobs.length) return;
        return ctx.sync().then(function () {
          jobs.forEach(function (j) {
            var r = j.found.items[j.nth];
            if (!r) return;
            r = r.insertText(lunarText(j.date), "Replace");
            if (settings.font) r.font.name = settings.font;
          });
          return ctx.sync();
        });
      });
    }).catch(function (err) { console.warn("Khmer Date auto-convert:", err); })   // e.g. the paragraph was deleted meanwhile
      .then(function () { autoConv.busy = false; });
  }
  // PowerPoint: the text box with the cursor, checked whenever the selection changes.
  function pptChanged() {
    if (autoConv.busy) return;
    autoConv.busy = true;
    PowerPoint.run(function (ctx) {
      var shapes = ctx.presentation.getSelectedShapes();
      shapes.load("items/id");
      var tr = ctx.presentation.getSelectedTextRange();
      tr.load("start,length");
      return ctx.sync().then(function () {
        if (shapes.items.length !== 1 || tr.length) return;
        var shape = shapes.items[0], all = shape.textFrame.textRange;
        all.load("text");
        return ctx.sync().then(function () {
          var text = all.text.slice(0, tr.start);
          var m = K.typedDate(text, true);
          if (!m || !firstTime(shape.id + "|" + m.index + "|" + m.text)) return;
          var r = all.getSubstring(m.index, m.length);
          r.text = lunarText(m.date);
          if (settings.font) r.font.name = settings.font;
          return ctx.sync();
        });
      });
    }).catch(function () { /* no text selected */ })
      .then(function () { autoConv.busy = false; });
  }

  // ---------- Month calendar ----------
  function renderCalendar() {
    var y = state.viewYear, m = state.viewMonth;
    $("calTitle").textContent = lang === "en"
      ? new Date(y, m, 1).toLocaleDateString("en-GB", { month: "long", year: "numeric" })
      : "ខែ" + K.SOLAR_MONTHS[m] + " " + K.toKhmerDigits(y);
    var cal = $("calendar");
    cal.innerHTML = "";
    (lang === "en" ? ["Su", "Mo", "Tu", "We", "Th", "Fr", "Sa"] : ["អា", "ច", "អ", "ពុ", "ព្រ", "សុ", "ស"]).forEach(function (w) {
      var el = document.createElement("div");
      el.className = "wd";
      el.textContent = w;
      cal.appendChild(el);
    });
    var first = new Date(y, m, 1).getDay();
    for (var i = 0; i < first; i++) cal.appendChild(document.createElement("div"));
    var days = new Date(y, m + 1, 0).getDate();
    var today = startOfDay(new Date());
    for (var d = 1; d <= days; d++) {
      var date = new Date(y, m, d);
      var k = K.convert(date);
      var cell = document.createElement("div");
      var hol = K.holidaysOn(date).filter(function (h) { return h.dayOff; });
      cell.className = "cell" + (k.isSilDay ? " sil" : "") + (hol.length ? " holiday" : "") +
        (sameDay(date, today) ? " today" : "") + (sameDay(date, state.date) ? " selected" : "");
      var lunar = K.toKhmerDigits(k.lunarDay) + (k.waxing ? "កើត" : "រោច");
      if (k.waxing && k.lunarDay === 1) lunar = k.lunarMonthName;
      cell.innerHTML = '<span class="g"></span><span class="l"></span>';
      cell.querySelector(".g").textContent = num(d);
      cell.querySelector(".l").textContent = lunar;
      cell.title = K.format(date, "lunarFull", true) + (hol.length ? "\n" + holidayName(hol[0].name) : "");
      cell.addEventListener("click", selectDate.bind(null, date));
      cal.appendChild(cell);
    }
    renderHolidays();
  }

  function renderHolidays() {
    var ul = $("holidayList");
    ul.innerHTML = "";
    var seen = {};
    K.holidays(state.viewYear).forEach(function (h) {
      if (h.date.getMonth() !== state.viewMonth || seen[h.name + h.date.getDate()]) return;
      seen[h.name + h.date.getDate()] = true;
      var li = document.createElement("li");
      li.innerHTML = '<span class="n"></span><span class="d"></span>';
      li.querySelector(".n").textContent = holidayName(h.name) + (h.dayOff ? "" : t("notDayOff"));
      li.querySelector(".d").textContent = t("dayOfMonth", h.date.getDate());
      ul.appendChild(li);
    });
  }

  function renderDayInfo() {
    var info = [];
    K.holidaysOn(state.date).forEach(function (h) { info.push(holidayName(h.name)); });
    $("dayInfo").textContent = info.join(" • ");
  }

  // ---------- Lunar → solar lookup ----------
  function fillOptions(sel, count, label) {
    var keep = sel.value;
    sel.innerHTML = "";
    for (var i = 0; i < count; i++) {
      var o = document.createElement("option");
      o.value = label.offset ? i + label.offset : i;
      o.textContent = label(i);
      sel.appendChild(o);
    }
    if (keep !== "") sel.value = keep;
  }
  function dayLabel(i) { return num(i + 1); }
  dayLabel.offset = 1;
  function fillLanguageOptions() {
    fillOptions($("lkDay"), 15, dayLabel);
    fillOptions($("lkMonth"), K.LUNAR_MONTHS.length, lunarMonthLabel);
    fillOptions($("placeSelect"), K.PROVINCES.length, placeLabel);
  }

  function setupLookup() {
    $("lkYear").value = new Date().getFullYear();
    $("lkBtn").addEventListener("click", function () {
      var ul = $("lkResult");
      ul.innerHTML = "";
      var y = +$("lkYear").value;
      if (!(y >= 1800 && y <= 2299)) { setStatus(t("yearRange"), true); return; }
      var found = K.findLunar(y, +$("lkMonth").value, +$("lkDay").value, $("lkPhase").value === "1");
      if (!found.length) {
        var li = document.createElement("li");
        li.textContent = t("notFound");
        ul.appendChild(li);
      }
      found.forEach(function (date) {
        var li = document.createElement("li");
        var span = document.createElement("span");
        span.textContent = lang === "en" ? enDate(date, true) : K.format(date, "solarFull", true);
        var b = document.createElement("button");
        b.type = "button"; b.className = "secondary"; b.textContent = t("select");
        b.addEventListener("click", function () { selectDate(date); });
        li.appendChild(span); li.appendChild(b);
        ul.appendChild(li);
      });
      setStatus("");
    });
  }

  function setupSettings() {
    var sel = $("placeSelect");
    sel.value = settings.place;
    sel.addEventListener("change", function () { settings.place = +sel.value; saveSettings(); renderFormats(); });
    $("fontSelect").value = settings.font;
    $("fontSelect").addEventListener("change", function () { settings.font = $("fontSelect").value; saveSettings(); });
    $("autoUpdate").checked = settings.auto;
    $("autoUpdate").addEventListener("change", function () { settings.auto = $("autoUpdate").checked; saveSettings(); });
    $("refreshBtn").addEventListener("click", function () { refreshWordDates(false); });
  }

  function selectDate(date) {
    state.date = startOfDay(date);
    state.viewYear = state.date.getFullYear();
    state.viewMonth = state.date.getMonth();
    $("dateInput").value = isoDate(state.date);
    renderAll();
  }

  function renderAll() {
    try {
      renderFormats();
      renderCalendar();
      renderDayInfo();
      setStatus("");
    } catch (e) {
      setStatus(e.message, true);
    }
  }

  // Public holidays announced by the government: holidays.json next to this page, kept current by a weekly
  // GitHub Action. The last copy is cached, so the pane also works offline; without one the rules are used.
  var HOL_KEY = "khmerDate.holidays";
  function holidaysDate() { var d = K.holidayData && K.holidayData(); return d ? d.updated : ""; }
  function loadHolidays() {
    try { var c = JSON.parse(localStorage.getItem(HOL_KEY) || "null"); if (c) K.setHolidayData(c); } catch (e) { /* ignore */ }
    if (!window.fetch) return;
    fetch("holidays.json", { cache: "no-cache" }).then(function (r) { return r.ok ? r.json() : null; }).then(function (d) {
      if (!d || !d.years || d.updated === holidaysDate()) return;
      K.setHolidayData(d);
      try { localStorage.setItem(HOL_KEY, JSON.stringify(d)); } catch (e) { /* ignore */ }
      if (started) { renderCalendar(); renderDayInfo(); showVersion(); }
    }).catch(function () { /* offline: keep the cached copy */ });
  }
  function showVersion() {
    var h = holidaysDate();
    $("aboutVer").textContent = t("version", VERSION) + (h ? " · " + t("holUpdated", lang === "km" ? K.toKhmerDigits(h) : h) : "");
  }

  function init(info) {
    loadHolidays();
    var hostNames = { Word: "Word", Excel: "Excel", PowerPoint: "PowerPoint", OneNote: "OneNote", Outlook: "Outlook" };
    state.host = info && info.host ? info.host : null;
    state.hostName = state.host ? (hostNames[state.host] || state.host) : null;
    setupLanguage();
    // Features that need the newer Word/Excel APIs appear only where Office has them (not in Office 2013);
    // inserting a date uses the common API and works everywhere.
    var has = function (set, v) {
      try { return !!(Office.context.requirements && Office.context.requirements.isSetSupported(set, v)); } catch (e) { return false; }
    };
    var wordApi = state.host === "Word" && !!window.Word && has("WordApi", "1.1");
    var excelApi = state.host === "Excel" && !!window.Excel && has("ExcelApi", "1.2");
    if (excelApi) {
      $("excelCard").hidden = false;
      var sel = $("excelFormat");
      K.formats.forEach(function (key) {
        if (key === "official") return;
        var o = document.createElement("option");
        o.value = key;
        o.dataset.fmt = key;
        o.textContent = t("fmt_" + key);
        sel.appendChild(o);
      });
      $("convertCellsBtn").addEventListener("click", convertCells);
    }

    if (wordApi || excelApi) {
      $("insertMonthBtn").hidden = false;
      $("insertMonthBtn").addEventListener("click", insertMonth);
    }
    if (autoSupported()) {
      $("autoCard").hidden = false;
      $("autoConvert").checked = !!settings.autoConvert;
      $("autoConvert").addEventListener("change", function () {
        settings.autoConvert = $("autoConvert").checked;
        saveSettings();
        setAutoConvert(settings.autoConvert);
      });
      if (settings.autoConvert) setAutoConvert(true);
    }
    if (wordApi) {
      $("wordSettings").hidden = false;
      refreshWordDates(true); // documents with auto-update dates open this pane: bring them up to date
    }
    setupSettings();
    setupLookup();

    $("dateInput").addEventListener("change", function (e) {
      if (!e.target.value) return;
      var p = e.target.value.split("-").map(Number);
      selectDate(new Date(p[0], p[1] - 1, p[2]));
    });
    $("todayBtn").addEventListener("click", function () { selectDate(new Date()); });
    $("khmerDigits").addEventListener("change", renderAll);
    $("prevMonth").addEventListener("click", function () { shiftMonth(-1); });
    $("nextMonth").addEventListener("click", function () { shiftMonth(1); });
    selectDate(state.date);
  }

  // Khmer for Khmer Office, English otherwise; the button switches and the choice is remembered.
  var khmerTexts = null;
  function setupLanguage() {
    khmerTexts = {};
    document.querySelectorAll("[data-i18n]").forEach(function (el) { khmerTexts[el.dataset.i18n] = el.textContent; });
    document.querySelectorAll("[data-i18n-aria]").forEach(function (el) { khmerTexts[el.dataset.i18nAria] = el.getAttribute("aria-label"); });
    var officeLang = "";
    try { officeLang = (window.Office && Office.context && Office.context.displayLanguage) || ""; } catch (e) { /* not in Office */ }
    if (!officeLang) officeLang = navigator.language || "";
    lang = settings.lang || (/^km/i.test(officeLang) ? "km" : "en");
    $("langBtn").addEventListener("click", function () {
      settings.lang = lang === "km" ? "en" : "km";
      saveSettings();
      applyLanguage(settings.lang);
      renderAll();
    });
    applyLanguage(lang);
  }
  function applyLanguage(l) {
    lang = l;
    var en = STRINGS.en;
    document.documentElement.lang = l;
    document.querySelectorAll("[data-i18n]").forEach(function (el) {
      el.textContent = l === "en" ? (en[el.dataset.i18n] || khmerTexts[el.dataset.i18n]) : khmerTexts[el.dataset.i18n];
    });
    document.querySelectorAll("[data-i18n-aria]").forEach(function (el) {
      el.setAttribute("aria-label", l === "en" ? en[el.dataset.i18nAria] : khmerTexts[el.dataset.i18nAria]);
    });
    document.title = l === "en" ? en.title : khmerTexts.title;
    $("hostInfo").textContent = state.hostName ? t("connected", state.hostName) : t("preview");
    var btn = $("langBtn");
    btn.textContent = l === "en" ? "ខ្មែរ" : "English";
    btn.lang = l === "en" ? "km" : "en";
    btn.title = l === "en" ? "ប្ដូរទៅភាសាខ្មែរ" : "Switch to English";
    document.querySelectorAll("#excelFormat option").forEach(function (o) { o.textContent = t("fmt_" + o.dataset.fmt); });
    fillLanguageOptions();
    var ul = $("lkResult"); if (ul) ul.innerHTML = "";
    showVersion();
  }

  function shiftMonth(delta) {
    var d = new Date(state.viewYear, state.viewMonth + delta, 1);
    state.viewYear = d.getFullYear();
    state.viewMonth = d.getMonth();
    renderCalendar();
  }

  var started = false;
  function start(info) { if (!started) { started = true; init(info); } }
  if (window.Office && Office.onReady) Office.onReady(start);
  // Fallback for opening the page in a normal browser (office.js blocked or slow)
  setTimeout(function () { start(null); }, 1500);
})();
