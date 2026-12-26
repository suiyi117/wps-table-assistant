(function (root) {
  "use strict";

  var RULES = [
    { id: "invisible", name: "清除不可见字符", desc: "去掉零宽空格、BOM、不换行空格" },
    { id: "linebreaks", name: "清除单元格换行与制表符", desc: "去掉单元格内意外的回车、换行与 Tab" },
    { id: "trim", name: "去除首尾空白与多余连续空格", desc: "清掉首尾空格，并把连续空白收成单空格" },
    { id: "all_spaces", name: "去除全部空格（含全角空格）", desc: "适合中文姓名、单位、电话等不需保留空格的列" },
    { id: "halfwidth", name: "全角数字与字母转半角", desc: "把 １２３、ＡＢＣ 等全角数字和字母转为半角，保留正常中文括号与标点" },
    { id: "date_iso", name: "统一日期为 YYYY-MM-DD", desc: "转换常见年月日、零点时间戳及 Excel 序列日期，歧义日期保留原文并提醒" },
    { id: "phone_text", name: "电话/证件/编号去空格并按文本保留", desc: "去掉号码/证件/卡号空格与连字符并以文本格式写入，疑似缺前导零只提醒不猜补" }
  ];

  function pad2(n) {
    return n < 10 ? "0" + n : String(n);
  }

  function escapeCell(value) {
    if (root.TableInput && typeof root.TableInput.asText === "function") {
      return root.TableInput.asText(value);
    }
    var text = value == null ? "" : String(value);
    return /^[\s\u200b]*[=+@"-]/.test(text) ? "'" + text : text;
  }

  function isValidYmd(y, m, d) {
    if (y < 1900 || y > 2100 || m < 1 || m > 12 || d < 1 || d > 31) return false;
    var dt = new Date(Date.UTC(y, m - 1, d));
    return dt.getUTCFullYear() === y && (dt.getUTCMonth() + 1) === m && dt.getUTCDate() === d;
  }

  function stepInvisible(val) {
    var next = val.replace(/[\u200b\u200c\u200d\ufeff\u00a0\u00ad\u200e\u200f\u2060]+/g, "");
    return next !== val ? { value: next, reason: "清除不可见字符" } : null;
  }

  function stepLinebreaks(val, mode) {
    var rep = mode === "space" ? " " : "";
    var next = val.replace(/[\r\n\t]+/g, rep);
    return next !== val ? { value: next, reason: "清除单元格内换行/制表符" } : null;
  }

  function stepTrim(val) {
    var next = val.replace(/^[\s\u3000]+|[\s\u3000]+$/g, "").replace(/[ \u3000]{2,}/g, " ");
    return next !== val ? { value: next, reason: "去除首尾及多余连续空格" } : null;
  }

  function stepAllSpaces(val) {
    var next = val.replace(/[ \u3000\u00a0\t]+/g, "");
    return next !== val ? { value: next, reason: "去除全部空格" } : null;
  }

  function stepHalfwidth(val) {
    var next = val.replace(/[\uff10-\uff19\uff21-\uff3a\uff41-\uff5a]/g, function (ch) {
      return String.fromCharCode(ch.charCodeAt(0) - 65248);
    });
    return next !== val ? { value: next, reason: "全角数字/字母转半角" } : null;
  }

  function cleanDate(value) {
    var raw = value == null ? "" : String(value);
    var trimmed = raw.trim();
    if (!trimmed) return null;

    var iso = /^(\d{4})-(\d{2})-(\d{2})$/.exec(trimmed);
    if (iso) {
      if (!isValidYmd(Number(iso[1]), Number(iso[2]), Number(iso[3]))) {
        return { status: "歧义保留", suggested: raw, reason: "日期数值无效，保留原文" };
      }
      if (trimmed !== raw) return { status: "可应用", suggested: trimmed, reason: "去除日期首尾空白" };
      return null;
    }

    // 导出系统常见的「日期 + 时间」：仅 00:00:00（含 .000 / Z）零点自动去掉时间，非零点保留原文防止丢失时间。
    var dtMatch = /^(\d{4})\s*[.\-\/．／\uff0d\u2013年]\s*(\d{1,2})\s*[.\-\/．／\uff0d\u2013月]\s*(\d{1,2})\s*日?[ T]+(\d{1,2}):(\d{2})(?::(\d{2})(?:\.(\d+))?)?(?:Z)?$/i.exec(trimmed);
    if (dtMatch) {
      var dy = Number(dtMatch[1]), dm = Number(dtMatch[2]), dd = Number(dtMatch[3]);
      var hh = Number(dtMatch[4]), mm = Number(dtMatch[5]), ss = Number(dtMatch[6] || 0);
      var frac = Number(dtMatch[7] || 0);
      if (!isValidYmd(dy, dm, dd)) {
        return { status: "歧义保留", suggested: raw, reason: "日期数值无效，保留原文" };
      }
      if (hh > 23 || mm > 59 || ss > 59) {
        return { status: "歧义保留", suggested: raw, reason: "时间数值无效，保留原文" };
      }
      if (hh === 0 && mm === 0 && ss === 0 && frac === 0) {
        return { status: "可应用", suggested: dy + "-" + pad2(dm) + "-" + pad2(dd), reason: "去除零点时间并统一为 YYYY-MM-DD" };
      }
      return { status: "歧义保留", suggested: raw, reason: "含具体时分秒，保留原文避免丢失时间" };
    }

    // 四位年份：支持 . - / 年月日 以及全角 ． ／ －
    var ymd = /^(\d{4})\s*[.\-\/．／\uff0d\u2013年]\s*(\d{1,2})\s*[.\-\/．／\uff0d\u2013月]\s*(\d{1,2})\s*日?$/.exec(trimmed);
    if (ymd) {
      var y = Number(ymd[1]), m = Number(ymd[2]), d = Number(ymd[3]);
      if (!isValidYmd(y, m, d)) {
        return { status: "歧义保留", suggested: raw, reason: "日期数值无效，保留原文" };
      }
      return { status: "可应用", suggested: y + "-" + pad2(m) + "-" + pad2(d), reason: "统一日期为 YYYY-MM-DD" };
    }

    var compact = /^(\d{4})(\d{2})(\d{2})$/.exec(trimmed);
    if (compact) {
      var cy = Number(compact[1]), cm = Number(compact[2]), cd = Number(compact[3]);
      if (!isValidYmd(cy, cm, cd)) {
        return { status: "歧义保留", suggested: raw, reason: "日期数值无效，保留原文" };
      }
      return { status: "可应用", suggested: cy + "-" + pad2(cm) + "-" + pad2(cd), reason: "8 位数字转 YYYY-MM-DD" };
    }

    var serialMatch = /^(\d{5})(?:\.(\d+))?$/.exec(trimmed);
    if (serialMatch) {
      var serial = Number(serialMatch[1]);
      var serialFrac = serialMatch[2] ? Number(serialMatch[2]) : 0;
      if (serial >= 20000 && serial <= 73050) {
        if (serialFrac > 0) {
          return { status: "歧义保留", suggested: raw, reason: "含具体时间的 Excel 日期序列值，保留原文避免丢失时间" };
        }
        var ms = Date.UTC(1899, 11, 30) + serial * 86400000;
        var dt = new Date(ms);
        var formatted = dt.getUTCFullYear() + "-" + pad2(dt.getUTCMonth() + 1) + "-" + pad2(dt.getUTCDate());
        return { status: "可应用", suggested: formatted, reason: "Excel 日期序列值换算（请核对原表显示格式）" };
      }
    }

    if (/^\d{1,2}[.\-\/．／\uff0d]\d{1,2}[.\-\/．／\uff0d]\d{2,4}$/.test(trimmed)) {
      return { status: "歧义保留", suggested: raw, reason: "年份位数或月日顺序存在歧义，保留原文" };
    }

    return { status: "歧义保留", suggested: raw, reason: "无法无歧义识别日期格式，保留原文" };
  }

  function cleanPhone(value) {
    var raw = value == null ? "" : String(value);
    var trimmed = raw.trim();
    if (!trimmed) return null;
    var stripped = raw
      .replace(/^\s*[（(]\s*(0\d{2,3})\s*[）)]/, "$1")
      .replace(/\uff0b/g, "+")
      .replace(/[\uff38\uff58]/g, "X")
      .replace(/[\s\u3000\u200b\u200c\u200d\ufeff\u00a0\u00ad\u200e\u200f\u2060\-\uff0d\u2013\u2014]+/g, "");
    // 18 位中国居民身份证号（含末位 X/x）
    if (/^\d{17}[\dXx]$/.test(stripped)) {
      var idNorm = stripped.toUpperCase();
      if (idNorm !== raw) {
        return { status: "可应用", suggested: idNorm, reason: "整理证件号并按文本保留" };
      }
      return null;
    }
    if (/^\+?\d{7,19}$/.test(stripped)) {
      var digits = stripped.charAt(0) === "+" ? stripped.slice(1) : stripped;
      var tenDigitWarn = digits.length === 10 && digits.charAt(0) !== "0" && stripped.charAt(0) !== "+";
      var warnNote = "10 位号码（疑似缺区号前导零或少一位数字），不自动补齐，请人工核对";
      if (stripped !== raw) {
        return {
          status: "可应用",
          suggested: stripped,
          reason: tenDigitWarn ? "去空格并按文本保留（" + warnNote + "）" : "去空格并按文本保留"
        };
      }
      if (tenDigitWarn) {
        return { status: "歧义保留", suggested: raw, reason: warnNote };
      }
      return null;
    }
    return { status: "歧义保留", suggested: raw, reason: "含非号码字符或长度异常，保留原文" };
  }

  function looksLikeDate(val) {
    var t = String(val || "").trim();
    if (!t) return false;
    if (/^\d{4}\s*[.\-\/．／\uff0d\u2013年]\s*\d{1,2}\s*[.\-\/．／\uff0d\u2013月]\s*\d{1,2}\s*日?(?:[ T]+\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?Z?)?$/i.test(t)) return true;
    if (/^\d{1,2}[.\-\/．／\uff0d]\d{1,2}[.\-\/．／\uff0d]\d{2,4}$/.test(t)) return true;
    if (/^(19|20)\d{2}(0[1-9]|1[0-2])(0[1-9]|[12]\d|3[01])$/.test(t)) return true;
    var sm = /^(\d{5})(?:\.\d+)?$/.exec(t);
    if (sm) {
      var n = Number(sm[1]);
      return n >= 30000 && n <= 60000;
    }
    return false;
  }

  function looksLikePhone(val) {
    var t = String(val || "").trim();
    if (!t) return false;
    var s = t
      .replace(/^\s*[（(]\s*(0\d{2,3})\s*[）)]/, "$1")
      .replace(/\uff0b/g, "+")
      .replace(/[\uff38\uff58]/g, "X")
      .replace(/[\s\u3000\u200b\u200c\u200d\ufeff\u00a0\u00ad\u200e\u200f\u2060\-\uff0d\u2013\u2014]+/g, "");
    if (/^\d{17}[\dXx]$/.test(s)) return true;
    if (/^\d{16,19}$/.test(s)) return true;
    if (!/^\+?\d{8,13}$/.test(s)) return false;
    return /^(?:\+?86)?1[3-9]\d{9}$/.test(s) || /^0\d{2,3}\d{7,8}$/.test(s) || /^[1-9]\d{9}$/.test(s);
  }

  function scan(headers, rows) {
    var counts = {
      invisible: 0,
      linebreaks: 0,
      trim: 0,
      all_spaces: 0,
      halfwidth: 0,
      date_iso: 0,
      phone_text: 0
    };
    var colDateHits = [], colPhoneHits = [], colNonEmpty = [];
    var colHeaders = headers || [];
    var list = rows || [];

    list.forEach(function (row) {
      (row || []).forEach(function (cell, c) {
        var val = cell == null ? "" : String(cell);
        if (!val) return;
        colNonEmpty[c] = (colNonEmpty[c] || 0) + 1;
        if (stepInvisible(val)) counts.invisible++;
        if (stepLinebreaks(val)) counts.linebreaks++;
        if (stepTrim(val)) counts.trim++;
        if (stepAllSpaces(val)) counts.all_spaces++;
        if (stepHalfwidth(val)) counts.halfwidth++;
        if (looksLikeDate(val)) colDateHits[c] = (colDateHits[c] || 0) + 1;
        if (looksLikePhone(val)) colPhoneHits[c] = (colPhoneHits[c] || 0) + 1;
      });
    });

    var nonDateHeader = /(编号|工号|序号|邮编|金额|数量|人数|得分|成绩|年龄|价格|单价|总价|费用|收入|积分|学号|代码|ID)/i;
    var dateCols = [], phoneCols = [], anyDateCols = [], anyPhoneCols = [];
    var cCount = Math.max(colHeaders.length, colNonEmpty.length);
    for (var c = 0; c < cCount; c++) {
      var h = String(colHeaders[c] || "").trim();
      var total = colNonEmpty[c] || 0;
      var dHits = colDateHits[c] || 0;
      var pHits = colPhoneHits[c] || 0;
      var isNonDate = nonDateHeader.test(h);
      if (dHits > 0 && !isNonDate) anyDateCols.push(c);
      if (pHits > 0) anyPhoneCols.push(c);
      if (/(日期|时间|出生|填报日|报到日|入职|截止)/.test(h) || (!isNonDate && total > 0 && dHits / total >= 0.5)) {
        dateCols.push(c);
      }
      if (/(电话|手机|联系方式|座机|固话|号码|身份证|证件|银行卡|卡号|账号)/.test(h) || (total > 0 && pHits / total >= 0.5)) {
        phoneCols.push(c);
      }
    }

    list.forEach(function (row) {
      dateCols.forEach(function (c) {
        if (c < row.length && cleanDate(row[c])) counts.date_iso++;
      });
      phoneCols.forEach(function (c) {
        if (c < row.length && cleanPhone(row[c])) counts.phone_text++;
      });
    });

    var recommended = [];
    if (counts.invisible > 0) recommended.push("invisible");
    if (counts.linebreaks > 0) recommended.push("linebreaks");
    if (counts.all_spaces > 0 && counts.all_spaces === counts.trim) {
      recommended.push("trim");
    } else if (counts.all_spaces > 0) {
      var hasCjkOrFullSpace = list.some(function (row) {
        return (row || []).some(function (cell) {
          var s = cell == null ? "" : String(cell);
          return /\u3000/.test(s) || /[\u4e00-\u9fa5][ \u3000]+[\u4e00-\u9fa5]/.test(s);
        });
      });
      recommended.push(hasCjkOrFullSpace ? "all_spaces" : "trim");
    } else if (counts.trim > 0) {
      recommended.push("trim");
    }
    if (counts.halfwidth > 0) recommended.push("halfwidth");
    if (counts.date_iso > 0) recommended.push("date_iso");
    if (counts.phone_text > 0) recommended.push("phone_text");

    return {
      totalRows: list.length,
      totalCols: cCount,
      counts: counts,
      dateCols: dateCols,
      phoneCols: phoneCols,
      anyDateCols: anyDateCols,
      anyPhoneCols: anyPhoneCols,
      recommended: recommended
    };
  }

  function applyPipeline(raw, activeSet, options) {
    var opts = options || {};
    var cur = raw == null ? "" : String(raw);
    if (!cur) return null;
    var reasons = [];
    var ambiguousReason = "";

    if (activeSet.invisible) {
      var r1 = stepInvisible(cur);
      if (r1) { cur = r1.value; reasons.push(r1.reason); }
    }
    if (activeSet.linebreaks) {
      var r2 = stepLinebreaks(cur, opts.linebreakMode);
      if (r2) { cur = r2.value; reasons.push(r2.reason); }
    }
    if (activeSet.halfwidth) {
      var r3 = stepHalfwidth(cur);
      if (r3) { cur = r3.value; reasons.push(r3.reason); }
    }
    // 日期列先做首尾空白整理并识别日期，防止「去除全部空格」把「2026-12-01 00:00:00」揉碎。
    var isDateTarget = activeSet.date_iso && (!opts.dateCols || opts.dateCols.indexOf(opts.colIndex) >= 0);
    if (isDateTarget) {
      var rTrimDate = stepTrim(cur);
      if (rTrimDate && (activeSet.trim || activeSet.all_spaces)) {
        cur = rTrimDate.value;
        reasons.push(rTrimDate.reason);
      }
      var rd = cleanDate(cur);
      if (rd) {
        if (rd.status === "可应用") {
          cur = rd.suggested;
          reasons.push(rd.reason);
        } else {
          ambiguousReason = rd.reason;
        }
      }
    } else if (activeSet.all_spaces) {
      var r4 = stepAllSpaces(cur);
      if (r4) { cur = r4.value; reasons.push(r4.reason); }
    } else if (activeSet.trim) {
      var r5 = stepTrim(cur);
      if (r5) { cur = r5.value; reasons.push(r5.reason); }
    }
    if (activeSet.phone_text && (!opts.phoneCols || opts.phoneCols.indexOf(opts.colIndex) >= 0)) {
      var rp = cleanPhone(cur);
      if (rp) {
        if (rp.status === "可应用") {
          cur = rp.suggested;
          reasons.push(rp.reason);
        } else {
          ambiguousReason = ambiguousReason ? ambiguousReason + "；" + rp.reason : rp.reason;
        }
      }
    }

    if (cur !== raw) {
      return {
        status: "可应用",
        suggested: cur,
        reason: reasons.join("；") + (ambiguousReason ? "（" + ambiguousReason + "）" : "")
      };
    }
    if (ambiguousReason) {
      return { status: "歧义保留", suggested: raw, reason: ambiguousReason };
    }
    return null;
  }

  function createSession(headers, rows, options) {
    var opts = options || {};
    var startRow = Number(opts.startRow) || 1;
    var originalRows = (rows || []).map(function (row) {
      return (row || []).map(function (cell) { return cell == null ? "" : String(cell); });
    });
    var colHeaders = (headers || []).slice();
    var ruleList = Array.isArray(opts.rules) ? opts.rules : [];
    var activeSet = Object.create(null);
    ruleList.forEach(function (id) { activeSet[id] = true; });

    var colCount = originalRows.length ? originalRows[0].length : colHeaders.length;
    var dateCols = null, phoneCols = null;
    var noDetectedDateCols = false, noDetectedPhoneCols = false;
    if (colCount > 1 && (activeSet.date_iso || activeSet.phone_text)) {
      var scanned = scan(colHeaders, originalRows);
      if (activeSet.date_iso) {
        dateCols = opts.dateCols || (scanned.dateCols.length ? scanned.dateCols :
          (scanned.anyDateCols.length ? scanned.anyDateCols : []));
        if (!dateCols.length) noDetectedDateCols = true;
      }
      if (activeSet.phone_text) {
        phoneCols = opts.phoneCols || (scanned.phoneCols.length ? scanned.phoneCols :
          (scanned.anyPhoneCols.length ? scanned.anyPhoneCols : []));
        if (!phoneCols.length) noDetectedPhoneCols = true;
      }
    }

    var items = [];
    var itemByCoord = Object.create(null);
    var nextId = 1;

    originalRows.forEach(function (row, r) {
      row.forEach(function (val, c) {
        var res = applyPipeline(val, activeSet, {
          colIndex: c,
          linebreakMode: opts.linebreakMode || "remove",
          dateCols: dateCols,
          phoneCols: phoneCols
        });
        if (!res) return;
        var item = {
          id: "cl" + (nextId++),
          rowIndex: r,
          displayRow: startRow + r,
          colIndex: c,
          colName: colHeaders[c] || ("第 " + (c + 1) + " 列"),
          original: val,
          suggested: res.suggested,
          reason: res.reason,
          status: res.status,
          excluded: false
        };
        items.push(item);
        itemByCoord[r + ":" + c] = item;
      });
    });

    function findItem(id) {
      for (var i = 0; i < items.length; i++) {
        if (items[i].id === id) return items[i];
      }
      return null;
    }

    function setExcluded(id, flag) {
      var item = findItem(id);
      if (!item || item.status !== "可应用") return false;
      item.excluded = !!flag;
      return true;
    }

    function toggleExclude(id) {
      var item = findItem(id);
      if (!item || item.status !== "可应用") return false;
      item.excluded = !item.excluded;
      return true;
    }

    function summary() {
      var applied = 0, excluded = 0, ambiguous = 0;
      items.forEach(function (item) {
        if (item.status === "歧义保留") ambiguous++;
        else if (item.excluded) excluded++;
        else applied++;
      });
      return {
        totalRows: originalRows.length,
        totalItems: items.length,
        applied: applied,
        excluded: excluded,
        ambiguous: ambiguous
      };
    }

    function outputRows() {
      return originalRows.map(function (row, r) {
        return row.map(function (val, c) {
          var item = itemByCoord[r + ":" + c];
          if (item && item.status === "可应用" && !item.excluded) return item.suggested;
          return val;
        });
      });
    }

    function toTsv(includeHeader, raw) {
      var fmt = raw ? function (v) { return v == null ? "" : String(v); } : escapeCell;
      var lines = [];
      if (includeHeader && colHeaders.length) {
        lines.push(colHeaders.map(fmt).join("\t"));
      }
      outputRows().forEach(function (row) {
        lines.push(row.map(function (cell) {
          return fmt(String(cell == null ? "" : cell).replace(/[\r\n\t]+/g, " "));
        }).join("\t"));
      });
      return lines.join("\n");
    }

    var textFormatCols = false;
    if (activeSet.phone_text) {
      textFormatCols = colCount <= 1 ? true : (phoneCols && phoneCols.length ? phoneCols.slice() : false);
    }
    if (activeSet.date_iso && colCount > 1 && dateCols && dateCols.length) {
      if (Array.isArray(textFormatCols)) {
        dateCols.forEach(function (ci) { if (textFormatCols.indexOf(ci) < 0) textFormatCols.push(ci); });
      } else if (!textFormatCols) {
        textFormatCols = dateCols.slice();
      }
    } else if (activeSet.date_iso && colCount <= 1) {
      textFormatCols = true;
    }

    return {
      headers: colHeaders,
      originalRows: originalRows,
      needsTextFormat: !!activeSet.phone_text,
      textFormatCols: textFormatCols,
      noDetectedDateCols: noDetectedDateCols,
      noDetectedPhoneCols: noDetectedPhoneCols,
      appliedDateCols: dateCols,
      appliedPhoneCols: phoneCols,
      getItems: function () { return items; },
      setExcluded: setExcluded,
      toggleExclude: toggleExclude,
      summary: summary,
      outputRows: outputRows,
      toTsv: toTsv
    };
  }

  root.TableClean = {
    RULES: RULES,
    cleanDate: cleanDate,
    cleanPhone: cleanPhone,
    scan: scan,
    createSession: createSession
  };
})(typeof window !== "undefined" ? window : this);
