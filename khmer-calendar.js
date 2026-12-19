/* Khmer Date. © 2026 All-in-One. All rights reserved. See LICENSE.txt. */
/*
 * Khmer calendar engine (ប្រតិទិនខ្មែរ) — lunar (ចន្ទគតិ) and solar (សុរិយគតិ).
 * Lunar rules follow the traditional Bodithey / Avoman / Aharkun method
 * (as described in "Pratitin Soryakkatik-Chankatik 1900-1999").
 * Works in the browser (window.KhmerCalendar) and in Node (module.exports).
 */
(function (root) {
  "use strict";

  var DIGITS = ["០", "១", "២", "៣", "៤", "៥", "៦", "៧", "៨", "៩"];
  var WEEKDAYS = ["អាទិត្យ", "ចន្ទ", "អង្គារ", "ពុធ", "ព្រហស្បតិ៍", "សុក្រ", "សៅរ៍"];
  var SOLAR_MONTHS = ["មករា", "កុម្ភៈ", "មីនា", "មេសា", "ឧសភា", "មិថុនា",
    "កក្កដា", "សីហា", "កញ្ញា", "តុលា", "វិច្ឆិកា", "ធ្នូ"];
  // 0..11 regular months starting at មិគសិរ, 12/13 = the two អាសាឍ of a leap-month year
  var LUNAR_MONTHS = ["មិគសិរ", "បុស្ស", "មាឃ", "ផល្គុន", "ចេត្រ", "ពិសាខ",
    "ជេស្ឋ", "អាសាឍ", "ស្រាពណ៍", "ភទ្របទ", "អស្សុជ", "កត្តិក", "បឋមាសាឍ", "ទុតិយាសាឍ"];
  var ANIMALS = ["ជូត", "ឆ្លូវ", "ខាល", "ថោះ", "រោង", "ម្សាញ់", "មមី", "មមែ", "វក", "រកា", "ច", "កុរ"];
  var SAKS = ["សំរឹទ្ធិស័ក", "ឯកស័ក", "ទោស័ក", "ត្រីស័ក", "ចត្វាស័ក", "បញ្ចស័ក",
    "ឆស័ក", "សប្តស័ក", "អដ្ឋស័ក", "នព្វស័ក"];

  var M = { MIGASIR: 0, BOSS: 1, CHETR: 4, PISAKH: 5, JESTH: 6, ASADH: 7, SRAP: 8, KADEUK: 11, PATHAMA: 12, TUTIYA: 13 };
  var DAY_MS = 86400000;

  function toKhmerDigits(v) {
    return String(v).replace(/[0-9]/g, function (d) { return DIGITS[+d]; });
  }

  // ---- traditional year coefficients (input: Buddhist Era year) ----
  function aharkun(be) { return Math.floor((be * 292207 + 499) / 800) + 4; }
  function kromthupul(be) { return 800 - ((be * 292207 + 499) % 800); }
  function isSolarLeap(be) { return kromthupul(be) <= 207; }
  function avoman(be) { return (11 * aharkun(be) + 25) % 692; }
  function bodithey(be) {
    var a = aharkun(be);
    return (Math.floor((11 * a + 25) / 692) + a + 29) % 30;
  }

  // 0 normal, 1 leap month, 2 leap day, 3 both (to be resolved)
  function boditheyLeap(be) {
    var bod = bodithey(be), avm = avoman(be);
    var monthLeap = (bod >= 25 || bod <= 5) ? 1 : 0;
    var dayLeap = 0;
    if (isSolarLeap(be)) {
      if (avm <= 126) dayLeap = 1;
    } else if (avm <= 137) {
      dayLeap = avoman(be + 1) === 0 ? 0 : 1; // case 137/0
    }
    if (bod === 25 && bodithey(be + 1) === 5) monthLeap = 0; // case 25/5
    if (bod === 24 && bodithey(be + 1) === 6) monthLeap = 1; // case 24/6
    if (monthLeap && dayLeap) return 3;
    if (monthLeap) return 1;
    if (dayLeap) return 2;
    return 0;
  }

  var leapCache = {};
  // Final year type: 0 normal (354 days), 1 leap month (384), 2 leap day (355)
  function yearType(be) {
    if (leapCache[be] !== undefined) return leapCache[be];
    var b = boditheyLeap(be), r;
    if (b === 3) r = 1;               // leap month this year, leap day pushed to next year
    else if (b === 1 || b === 2) r = b;
    else r = boditheyLeap(be - 1) === 3 ? 2 : 0;
    leapCache[be] = r;
    return r;
  }

  function daysInLunarMonth(month, be) {
    if (month === M.JESTH && yearType(be) === 2) return 30;
    if (month === M.PATHAMA || month === M.TUTIYA) return 30;
    return month % 2 === 0 ? 29 : 30;
  }

  function nextLunarMonth(month, be) {
    if (month === M.JESTH) return yearType(be) === 1 ? M.PATHAMA : M.ASADH;
    if (month === M.PATHAMA) return M.TUTIYA;
    if (month === M.TUTIYA) return M.SRAP;
    if (month === M.KADEUK) return M.MIGASIR;
    return month + 1;
  }

  function utcDays(y, m, d) { return Math.floor(Date.UTC(y, m, d) / DAY_MS); }

  // Epoch: 1 Jan 1900 = ១កើត ខែបុស្ស, inside the lunar cycle whose ជេស្ឋ/អាសាឍ fall in BE 2444.
  var EPOCH_DAY = utcDays(1900, 0, 1);
  // Anchor points every ~cycle so lookups stay fast. Each anchor = start of មិគសិរ.
  var anchors = null;
  function buildAnchors() {
    anchors = [];
    var day = EPOCH_DAY, month = M.BOSS, cycle = 2444;
    // walk back to the start of this cycle's មិគសិរ (29 days earlier)
    day -= daysInLunarMonth(M.MIGASIR, cycle);
    month = M.MIGASIR;
    // go back to ~1800
    while (cycle > 2344) {
      cycle -= 1;
      day -= cycleLength(cycle);
    }
    // forward to ~2300
    while (cycle <= 2845) {
      anchors.push({ day: day, cycle: cycle });
      day += cycleLength(cycle);
      cycle += 1;
    }
  }
  function cycleLength(cycle) {
    var t = yearType(cycle);
    return t === 1 ? 384 : t === 2 ? 355 : 354;
  }

  function lunarFromDayNumber(dn) {
    if (!anchors) buildAnchors();
    var lo = 0, hi = anchors.length - 1;
    if (dn < anchors[0].day || dn >= anchors[hi].day + cycleLength(anchors[hi].cycle)) {
      throw new RangeError("កាលបរិច្ឆេទនៅក្រៅដែនដែលគាំទ្រ (ឆ្នាំ ១៨០០–២៣០០)");
    }
    while (lo < hi) {
      var mid = (lo + hi + 1) >> 1;
      if (anchors[mid].day <= dn) lo = mid; else hi = mid - 1;
    }
    var a = anchors[lo], day = a.day, month = M.MIGASIR, cycle = a.cycle;
    while (dn >= day + daysInLunarMonth(month, cycle)) {
      day += daysInLunarMonth(month, cycle);
      month = nextLunarMonth(month, cycle);
    }
    var idx = dn - day; // 0..29
    return {
      cycle: cycle,
      month: month,
      dayIndex: idx,
      day: idx < 15 ? idx + 1 : idx - 14,
      waxing: idx < 15,
      daysInMonth: daysInLunarMonth(month, cycle)
    };
  }

  // ---- Khmer New Year ----
  // Moha Sangkran: the sun enters Aries (មេសរាសី). Mean ingress moves on by one Khmer solar year
  // (292207/800 = 365.25875 days); calibrated on 13 April 2024 22:17 (Phnom Penh time).
  var SANGKRAN_2024 = Date.UTC(2024, 3, 13, 15, 17); // 22:17 UTC+7
  var KHMER_YEAR_MS = 292207 / 800 * DAY_MS;
  // Lerng Sak (ថ្ងៃឡើងស័ក) follows the traditional bodithey rule; together they give a 3–4 day new year.
  var nyCache = {};
  function newYear(gy) {
    if (nyCache[gy]) return nyCache[gy];
    var t = new Date(SANGKRAN_2024 + (gy - 2024) * KHMER_YEAR_MS + 7 * 3600000);
    var sangkran = utcDays(gy, t.getUTCMonth(), t.getUTCDate());
    var be = gy + 544;
    var b = bodithey(be);
    if (boditheyLeap(be - 1) === 3) b = (b + 1) % 30;
    var month = b >= 6 ? M.CHETR : M.PISAKH, idx = b >= 6 ? b - 1 : b;
    var lerngSak = sangkran + 2;
    for (var dn = sangkran + 1; dn <= sangkran + 5; dn++) {
      var l = lunarFromDayNumber(dn);
      if (l.month === month && l.dayIndex === idx) { lerngSak = dn; break; }
    }
    var r = {
      sangkran: dayNumberToDate(sangkran),
      hour: t.getUTCHours(),
      minute: t.getUTCMinutes(),
      lerngSak: dayNumberToDate(lerngSak),
      days: lerngSak - sangkran + 1,
      sangkranDay: sangkran,
      lerngSakDay: lerngSak
    };
    nyCache[gy] = r;
    return r;
  }
  function dayNumberToDate(dn) {
    var u = new Date(dn * DAY_MS);
    return new Date(u.getUTCFullYear(), u.getUTCMonth(), u.getUTCDate());
  }

  function convert(date) {
    var y = date.getFullYear(), mo = date.getMonth(), d = date.getDate();
    var dn = utcDays(y, mo, d);
    var l = lunarFromDayNumber(dn);
    // BE year increases on ១រោច ខែពិសាខ (day after វិសាខបូជា)
    var be = y + 543;
    if (mo >= 3 && dn > visakBocheaDay(y)) be = y + 544;
    var ny = newYear(y);
    var ay = dn >= ny.sangkranDay ? y : y - 1;   // animal year changes at Moha Sangkran
    var gy = dn >= ny.lerngSakDay ? y : y - 1;   // sak and Chulasakarat change at Lerng Sak
    return {
      gregorian: { year: y, month: mo, day: d, weekday: date.getDay() },
      lunarDay: l.day,
      waxing: l.waxing,
      lunarMonth: l.month,
      lunarMonthName: LUNAR_MONTHS[l.month],
      daysInLunarMonth: l.daysInMonth,
      beYear: be,
      animal: ANIMALS[((ay - 4) % 12 + 12) % 12],
      sak: SAKS[(gy - 638) % 10],
      jsYear: gy - 638,
      isSilDay: l.day === 8 || l.day === 15 || (!l.waxing && l.day === l.daysInMonth - 15),
      leapYearType: yearType(l.cycle)
    };
  }

  var visakCache = {};
  function visakBocheaDay(gregYear) {
    if (visakCache[gregYear] !== undefined) return visakCache[gregYear];
    var dn = utcDays(gregYear, 3, 1);
    for (var i = 0; i < 70; i++, dn++) {
      var l = lunarFromDayNumber(dn);
      if (l.month === M.PISAKH && l.dayIndex === 14) { visakCache[gregYear] = dn; return dn; }
    }
    visakCache[gregYear] = utcDays(gregYear, 4, 31);
    return visakCache[gregYear];
  }

  function fmtNum(n, khmer) { return khmer === false ? String(n) : toKhmerDigits(n); }

  // ---- formatters ----
  var FORMATS = {
    lunarFull: function (k, kd) {
      return "ថ្ងៃ" + WEEKDAYS[k.gregorian.weekday] + " " + fmtNum(k.lunarDay, kd) +
        (k.waxing ? "កើត" : "រោច") + " ខែ" + k.lunarMonthName + " ឆ្នាំ" + k.animal +
        " " + k.sak + " ព.ស." + fmtNum(k.beYear, kd);
    },
    lunarShort: function (k, kd) {
      return fmtNum(k.lunarDay, kd) + (k.waxing ? "កើត" : "រោច") + " ខែ" + k.lunarMonthName +
        " ឆ្នាំ" + k.animal + " " + k.sak;
    },
    solarFull: function (k, kd) {
      var g = k.gregorian;
      return "ថ្ងៃ" + WEEKDAYS[g.weekday] + " ទី" + fmtNum(g.day, kd) + " ខែ" +
        SOLAR_MONTHS[g.month] + " ឆ្នាំ" + fmtNum(g.year, kd);
    },
    solarShort: function (k, kd) {
      var g = k.gregorian;
      return "ថ្ងៃទី" + fmtNum(g.day, kd) + " ខែ" + SOLAR_MONTHS[g.month] + " ឆ្នាំ" + fmtNum(g.year, kd);
    },
    numeric: function (k, kd) {
      var g = k.gregorian;
      var p = function (n) { return (n < 10 ? "0" : "") + n; };
      return fmtNum(p(g.day) + "/" + p(g.month + 1) + "/" + g.year, kd);
    },
    official: function (k, kd, opt) {
      // two-line heading used in Cambodian official letters
      var place = opt && opt.place ? opt.place : PROVINCES[0];
      return FORMATS.lunarFull(k, kd) + "\n" + place + " " + FORMATS.solarShort(k, kd);
    }
  };

  // Places for the official letter heading (capital first, then provinces A–Z in Khmer order)
  var PROVINCES = ["រាជធានីភ្នំពេញ", "ខេត្តបន្ទាយមានជ័យ", "ខេត្តបាត់ដំបង", "ខេត្តកំពង់ចាម", "ខេត្តកំពង់ឆ្នាំង",
    "ខេត្តកំពង់ស្ពឺ", "ខេត្តកំពង់ធំ", "ខេត្តកំពត", "ខេត្តកណ្ដាល", "ខេត្តកែប", "ខេត្តកោះកុង", "ខេត្តក្រចេះ",
    "ខេត្តមណ្ឌលគិរី", "ខេត្តឧត្តរមានជ័យ", "ខេត្តប៉ៃលិន", "ខេត្តព្រះសីហនុ", "ខេត្តព្រះវិហារ", "ខេត្តពោធិ៍សាត់",
    "ខេត្តព្រៃវែង", "ខេត្តរតនគិរី", "ខេត្តសៀមរាប", "ខេត្តស្ទឹងត្រែង", "ខេត្តស្វាយរៀង", "ខេត្តតាកែវ", "ខេត្តត្បូងឃ្មុំ"];

  function format(date, style, khmerDigits, options) {
    var fn = FORMATS[style] || FORMATS.lunarFull;
    return fn(convert(date), khmerDigits !== false, options);
  }

  // ---- lunar date → solar date ----
  // All days in a Gregorian year with the given lunar day (1–15), waxing flag and month index.
  function findLunar(gregYear, month, lunarDay, waxing) {
    var out = [], idx = (waxing ? 0 : 15) + lunarDay - 1;
    var start = utcDays(gregYear, 0, 1), end = utcDays(gregYear + 1, 0, 1);
    for (var dn = start; dn < end; dn++) {
      var l = lunarFromDayNumber(dn);
      if (l.month === month && l.dayIndex === idx) out.push(dayNumberToDate(dn));
    }
    return out;
  }

  // ---- Cambodian public holidays ----
  // Years announced by the government come from holidays.json on the website (setHolidayData), which a weekly
  // GitHub Action keeps up to date. Other years use the rules below: the list in use since 2024.
  var FIXED_HOLIDAYS = [
    [0, 1, "ទិវាចូលឆ្នាំសកល"],
    [0, 7, "ទិវាជ័យជម្នះលើរបបប្រល័យពូជសាសន៍"],
    [2, 8, "ទិវាអន្តរជាតិនារី"],
    [4, 1, "ទិវាពលកម្មអន្តរជាតិ"],
    [4, 14, "ព្រះរាជពិធីបុណ្យចម្រើនព្រះជន្ម ព្រះមហាក្សត្រ"],
    [5, 18, "ព្រះរាជពិធីបុណ្យចម្រើនព្រះជន្ម សម្តេចព្រះមហាក្សត្រី"],
    [8, 24, "ទិវាប្រកាសរដ្ឋធម្មនុញ្ញ"],
    [9, 15, "ទិវាប្រារព្ធពិធីគោរពព្រះវិញ្ញាណក្ខន្ធ ព្រះបរមរតនកោដ្ឋ"],
    [9, 29, "ព្រះរាជពិធីគ្រងព្រះបរមរាជសម្បត្តិ"],
    [10, 9, "ពិធីបុណ្យឯករាជ្យជាតិ"],
    [11, 29, "ទិវាសន្តិភាពនៅកម្ពុជា", 2024]   // [month, day, name, first year]
  ];
  var holidayData = null;   // { updated, years: { "2026": [["2026-01-01", "name", 1], ...] } }
  function setHolidayData(data) {
    holidayData = data && data.years ? data : null;
    holidayCache = {};
  }
  var holidayCache = {};
  function holidays(gregYear) {
    if (holidayCache[gregYear]) return holidayCache[gregYear];
    var list = [];
    var given = holidayData && holidayData.years[String(gregYear)];
    if (given) {
      given.forEach(function (h) {
        var p = String(h[0]).split("-");
        list.push({ date: new Date(+p[0], +p[1] - 1, +p[2]), name: h[1], dayOff: !!h[2] });
      });
      list.sort(function (a, b) { return a.date - b.date; });
      return (holidayCache[gregYear] = list);
    }
    return (holidayCache[gregYear] = ruleHolidays(gregYear));
  }
  function ruleHolidays(gregYear) {
    var list = [];
    function add(date, name, dayOff) { if (date && date.getFullYear() === gregYear) list.push({ date: date, name: name, dayOff: dayOff }); }
    function lunar(month, day, waxing) { return findLunar(gregYear, month, day, waxing)[0]; }
    function plus(date, n) { return date ? new Date(date.getFullYear(), date.getMonth(), date.getDate() + n) : null; }
    FIXED_HOLIDAYS.forEach(function (h) { if (!h[3] || gregYear >= h[3]) add(new Date(gregYear, h[0], h[1]), h[2], true); });
    var ny = newYear(gregYear);
    for (var i = 0; i < ny.days; i++) {
      add(plus(ny.sangkran, i), i === 0 ? "ពិធីបុណ្យចូលឆ្នាំខ្មែរ (មហាសង្ក្រាន្ត)" :
        i === ny.days - 1 ? "ពិធីបុណ្យចូលឆ្នាំខ្មែរ (ឡើងស័ក)" : "ពិធីបុណ្យចូលឆ្នាំខ្មែរ (វារៈវ័នបត)", true);
    }
    add(lunar(2, 15, true), "មាឃបូជា", false);
    var visak = lunar(M.PISAKH, 15, true);
    add(visak, "ពិធីបុណ្យវិសាខបូជា", true);
    add(plus(visak, 4), "ព្រះរាជពិធីច្រត់ព្រះនង្គ័ល", true);
    var pchum = lunar(9, 15, false);
    add(plus(pchum, -1), "ពិធីបុណ្យភ្ជុំបិណ្ឌ", true);
    add(pchum, "ពិធីបុណ្យភ្ជុំបិណ្ឌ", true);
    add(plus(pchum, 1), "ពិធីបុណ្យភ្ជុំបិណ្ឌ", true);
    var water = lunar(M.KADEUK, 15, true);
    add(plus(water, -1), "ព្រះរាជពិធីបុណ្យអុំទូក បណ្ដែតប្រទីប អកអំបុក សំពះព្រះខែ", true);
    add(water, "ព្រះរាជពិធីបុណ្យអុំទូក បណ្ដែតប្រទីប អកអំបុក សំពះព្រះខែ", true);
    add(plus(water, 1), "ព្រះរាជពិធីបុណ្យអុំទូក បណ្ដែតប្រទីប អកអំបុក សំពះព្រះខែ", true);
    list.sort(function (a, b) { return a.date - b.date; });
    return list;
  }
  function holidaysOn(date) {
    return holidays(date.getFullYear()).filter(function (h) {
      return h.date.getMonth() === date.getMonth() && h.date.getDate() === date.getDate();
    });
  }

  // A printable month: title "ខែធ្នូ ឆ្នាំ២០២៦", subtitle "ខែមិគសិរ – ខែបុស្ស ឆ្នាំមមី អដ្ឋស័ក ព.ស.២៥៧០" and
  // weeks of 7 cells from Sunday (null outside the month): { date, day, lunar: "៧កើត", sil, holidays, dayOff, sunday }.
  function month(gregYear, month0, khmerDigits) {
    var kd = khmerDigits !== false;
    var n = function (v) { return kd ? toKhmerDigits(v) : String(v); };
    var first = new Date(gregYear, month0, 1), last = new Date(gregYear, month0 + 1, 0);
    var a = convert(first), b = convert(last);
    var sub = "ខែ" + a.lunarMonthName + (a.lunarMonthName !== b.lunarMonthName ? " – ខែ" + b.lunarMonthName : "") +
      " ឆ្នាំ" + b.animal + " " + b.sak + " ព.ស." + n(b.beYear);
    var weeks = [], week = [];
    for (var i = 0; i < first.getDay(); i++) week.push(null);
    for (var d = 1; d <= last.getDate(); d++) {
      var date = new Date(gregYear, month0, d), k = convert(date), hol = holidaysOn(date);
      week.push({ date: date, day: n(d), lunar: n(k.lunarDay) + (k.waxing ? "កើត" : "រោច"), sil: k.isSilDay,
        holidays: hol.map(function (h) { return h.name; }), dayOff: hol.some(function (h) { return h.dayOff; }), sunday: date.getDay() === 0 });
      if (week.length === 7) { weeks.push(week); week = []; }
    }
    if (week.length) { while (week.length < 7) week.push(null); weeks.push(week); }
    return { title: "ខែ" + SOLAR_MONTHS[month0] + " ឆ្នាំ" + n(gregYear), subtitle: sub, weeks: weeks };
  }

  // ---- dates typed with digits: day first (18/12/2026, 18-12-2026, 18.12.2026) or ISO (2026-12-18) ----
  function asciiDigits(s) {
    return String(s).replace(/[\u17E0-\u17E9]/g, function (c) { return String(c.charCodeAt(0) - 0x17E0); });
  }
  var DATE_AT_END = /(^|[^0-9\/.\-])(?:(\d{1,2})([\/.\-])(\d{1,2})\3(\d{4})|(\d{4})([\/.\-])(\d{1,2})\7(\d{1,2}))$/;
  function validDate(y, m, d) {
    if (y < 1900 || y > 2100 || m < 1 || m > 12 || d < 1) return null;
    var dt = new Date(y, m - 1, d);
    return dt.getMonth() === m - 1 ? dt : null;
  }
  // The date written with digits (Latin or Khmer) at the end of text s, followed by at most one other
  // character: the one just typed (a space, a comma...). With needSeparator that character must be there,
  // so a date still being typed is left alone. Returns { index, length, text, date } or null.
  function typedDate(s, needSeparator) {
    s = String(s);
    var t = asciiDigits(s), last = t.slice(-1), sep = false;
    if (last && !/[0-9\/\-]/.test(last)) { sep = true; t = t.slice(0, -1); }
    if (needSeparator && !sep) return null;
    var m = DATE_AT_END.exec(t);
    if (!m) return null;
    var date = m[2] ? validDate(+m[5], +m[4], +m[2]) : validDate(+m[6], +m[8], +m[9]);
    if (!date) return null;
    var index = m.index + m[1].length;
    return { index: index, length: t.length - index, text: s.substr(index, t.length - index), date: date };
  }
  // A whole text that is a date (e.g. an Excel cell): the Date, or null.
  function parseDate(s) {
    s = String(s).trim();
    var r = typedDate(s, false);
    return r && r.index === 0 && r.length === s.length ? r.date : null;
  }

  var api = {
    month: month,
    typedDate: typedDate,
    parseDate: parseDate,
    convert: convert,
    format: format,
    formats: Object.keys(FORMATS),
    toKhmerDigits: toKhmerDigits,
    yearType: yearType,
    newYear: newYear,
    findLunar: findLunar,
    holidays: holidays,
    ruleHolidays: ruleHolidays,
    setHolidayData: setHolidayData,
    holidayData: function () { return holidayData; },
    holidaysOn: holidaysOn,
    PROVINCES: PROVINCES,
    WEEKDAYS: WEEKDAYS,
    SOLAR_MONTHS: SOLAR_MONTHS,
    LUNAR_MONTHS: LUNAR_MONTHS
  };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.KhmerCalendar = api;
})(typeof self !== "undefined" ? self : this);
