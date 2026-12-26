(function (root) {
  "use strict";

  function bindWindowPicker(selectEl, refreshEl, host, onChange, onError) {
    var sources = [];
    var pinned = null;
    if (!selectEl) return { getPin: function () { return null; }, reset: function () {} };
    var wrap = selectEl.parentNode;
    if (wrap) wrap.hidden = !host;

    function populate() {
      var selected = "", hits = 0;
      selectEl.options.length = 0;
      selectEl.add(new Option("跟随当前窗口", ""));
      sources.forEach(function (src, idx) {
        selectEl.add(new Option(src.title, String(idx)));
        if (pinned && pinned.title === src.title) {
          selected = String(idx);
          hits++;
        }
      });
      if (pinned && hits !== 1) {
        selected = "stale";
        selectEl.add(new Option("失效 · " + pinned.title, selected));
        selectEl.options[selectEl.options.length - 1].disabled = true;
      }
      selectEl.value = selected;
      selectEl.classList.toggle("pinned", !!pinned && selected !== "stale");
      selectEl.classList.toggle("unavailable", selected === "stale");
    }

    function reload() {
      if (!host || !root.TableInput) return;
      sources = [];
      try { sources = root.TableInput.windowSources(host); } catch (ignore) {}
      populate();
    }

    selectEl.onpointerdown = reload;
    selectEl.onkeydown = function (e) {
      if (!sources.length && (e.key === " " || e.key === "ArrowDown")) reload();
    };
    if (refreshEl) {
      refreshEl.onclick = function () {
        reload();
        selectEl.focus();
      };
    }
    selectEl.onchange = function () {
      if (selectEl.value === "stale") return;
      var src = sources[selectEl.value] || null;
      pinned = src;
      populate();
      if (src) {
        try {
          root.TableInput.activateSource(host, src);
          if (onChange) onChange(src);
        } catch (e) {
          selectEl.classList.add("unavailable");
          if (onError) onError(e.message || "无法激活所选窗口。");
        }
      } else if (onChange) {
        onChange(null);
      }
    };

    return {
      getPin: function () { return pinned; },
      reset: function () {
        pinned = null;
        sources = [];
        populate();
      }
    };
  }

  function applyColumnHeader(colRef, hasHeader) {
    if (!colRef) return null;
    var rawStart = colRef.rawStartRow || colRef.startRow;
    var rawCount = colRef.rawRowCount || (colRef.endRow - rawStart + 1);
    var rawSamples = Array.isArray(colRef.rawSamples) ? colRef.rawSamples : (colRef.samples || []);
    var useHeader = !!hasHeader && rawCount >= 2;
    var header = "";
    var dataStart = rawStart;
    var sampleVals;
    if (useHeader) {
      header = rawSamples.length ? String(rawSamples[0] == null ? "" : rawSamples[0]).trim() : "";
      dataStart = rawStart + 1;
      sampleVals = rawSamples.slice(1);
    } else {
      sampleVals = rawSamples.slice(0);
    }
    if (!header) header = root.TableFormula.colName(colRef.col) + "列";
    return {
      book: colRef.book,
      sheet: colRef.sheet,
      col: colRef.col,
      rawStartRow: rawStart,
      rawRowCount: rawCount,
      rawSamples: rawSamples,
      startRow: dataStart,
      endRow: colRef.endRow,
      rowCount: colRef.endRow - dataStart + 1,
      header: header,
      hasHeader: useHeader,
      trimmedWholeColumn: !!colRef.trimmedWholeColumn,
      address: colRef.address,
      label: (colRef.sheet ? colRef.sheet + "!" : "") + root.TableFormula.colName(colRef.col) + dataStart + ":" +
        root.TableFormula.colName(colRef.col) + colRef.endRow,
      samples: sampleVals
    };
  }

  function applyTableHeader(tableRef, hasHeader) {
    if (!tableRef) return null;
    var rawStart = tableRef.rawStartRow || tableRef.startRow;
    var rawCount = tableRef.rawRowCount || (tableRef.endRow - rawStart + 1);
    var rawSamples = Array.isArray(tableRef.rawSamples) ? tableRef.rawSamples : (tableRef.samples || []);
    var useHeader = !!hasHeader && rawCount >= 2;
    var dataStart = useHeader ? rawStart + 1 : rawStart;
    var rawHeaders = useHeader && rawSamples.length ? rawSamples[0] : [];
    var dataSamples = useHeader ? rawSamples.slice(1) : rawSamples.slice(0);
    var columns = [];
    var c;
    for (c = 0; c < tableRef.colCount; c++) {
      var colNum = tableRef.startCol + c;
      var letter = root.TableFormula.colName(colNum);
      var rawName = String(rawHeaders[c] == null ? "" : rawHeaders[c]).trim();
      columns.push({
        index: c,
        col: colNum,
        letter: letter,
        header: rawName || (letter + "列"),
        rawHeader: rawName,
        label: letter + " · " + (rawName || ("第" + (c + 1) + "列"))
      });
    }
    return {
      book: tableRef.book,
      sheet: tableRef.sheet,
      startCol: tableRef.startCol,
      endCol: tableRef.endCol,
      rawStartRow: rawStart,
      rawRowCount: rawCount,
      rawSamples: rawSamples,
      startRow: dataStart,
      endRow: tableRef.endRow,
      rowCount: tableRef.endRow - dataStart + 1,
      colCount: tableRef.colCount,
      hasHeader: useHeader,
      trimmedWholeColumn: !!tableRef.trimmedWholeColumn,
      address: tableRef.address,
      label: (tableRef.sheet ? tableRef.sheet + "!" : "") + tableRef.address,
      columns: columns,
      samples: dataSamples
    };
  }

  // 读取单个列引用并按是否含表头拆出表头文本和数据起止行。
  function pickColumnRef(host, pin, hasHeader) {
    var ref = root.TableInput.captureRangeRef(host, {
      singleColumn: true,
      source: pin || null,
      sampleLimit: 6
    });
    return applyColumnHeader({
      book: ref.book,
      sheet: ref.sheet,
      col: ref.startCol,
      rawStartRow: ref.startRow,
      rawRowCount: ref.rowCount,
      rawSamples: ref.samples.map(function (r) { return r[0]; }),
      endRow: ref.endRow,
      trimmedWholeColumn: !!ref.trimmedWholeColumn,
      address: ref.address
    }, hasHeader);
  }

  // 读取整表区域引用，拆出全部列清单与样本行，供表头下拉选列。
  function pickTableRef(host, pin, hasHeader) {
    var ref = root.TableInput.captureRangeRef(host, {
      minCols: 1,
      source: pin || null,
      sampleLimit: 6
    });
    return applyTableHeader({
      book: ref.book,
      sheet: ref.sheet,
      startCol: ref.startCol,
      endCol: ref.endCol,
      rawStartRow: ref.startRow,
      rawRowCount: ref.rowCount,
      rawSamples: ref.samples.slice(0),
      endRow: ref.endRow,
      colCount: ref.colCount,
      trimmedWholeColumn: !!ref.trimmedWholeColumn,
      address: ref.address
    }, hasHeader);
  }

  function pickCellStart(host, pin) {
    var ref = root.TableInput.captureRangeRef(host, {
      source: pin || null,
      sampleLimit: 1
    });
    return {
      book: ref.book,
      sheet: ref.sheet,
      col: ref.startCol,
      row: ref.startRow,
      address: root.TableFormula.colName(ref.startCol) + ref.startRow,
      label: (ref.sheet ? ref.sheet + "!" : "") + root.TableFormula.colName(ref.startCol) + ref.startRow
    };
  }

  function copyWithFallback(text, manualEl, onStatus, revisionCheck) {
    function fallback() {
      if (revisionCheck && !revisionCheck()) return;
      if (manualEl) {
        manualEl.hidden = false;
        manualEl.value = text;
        manualEl.focus();
        manualEl.select();
      }
      if (onStatus) onStatus("无法自动写入剪贴板，请按 Ctrl+C 或 ⌘C 复制下方已选内容。", false);
    }
    try {
      if (!root.navigator || !root.navigator.clipboard || typeof root.navigator.clipboard.writeText !== "function") {
        fallback();
        return;
      }
      root.navigator.clipboard.writeText(text).then(function () {
        if (revisionCheck && !revisionCheck()) return;
        if (manualEl) { manualEl.hidden = true; manualEl.value = ""; }
        if (onStatus) onStatus("已复制到剪贴板，请在目标单元格按 Ctrl+V 或 ⌘V 粘贴。", true);
      }, fallback);
    } catch (e) {
      fallback();
    }
  }

  root.RangePicker = {
    bindWindowPicker: bindWindowPicker,
    applyColumnHeader: applyColumnHeader,
    applyTableHeader: applyTableHeader,
    pickColumnRef: pickColumnRef,
    pickTableRef: pickTableRef,
    pickCellStart: pickCellStart,
    copyWithFallback: copyWithFallback
  };
})(window);
