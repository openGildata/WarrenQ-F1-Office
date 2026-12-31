// 选区读取在编辑器页内部完成。外部宿主只接收文本和相对位置。
(function () {
  var post = function (message) {
    var active = document.querySelector(".tab-pane.active");
    if (!active) return;
    message.id = active.dataset.tabId;
    var payload = JSON.stringify(message);
    try {
      var topWin = window.top || window;
      if (topWin.chrome && topWin.chrome.webview && typeof topWin.chrome.webview.postMessage === 'function') {
        topWin.chrome.webview.postMessage(payload);
        return;
      }
    } catch (ex) {}
    if (typeof invokeCSharpAction === 'function') invokeCSharpAction(payload);
  };
  window.__docSelLast = window.__docSelLast || { x: 0, y: 0 };
  var tryCall = function (obj, names, args) {
    if (!obj) return '';
    for (var i = 0; i < names.length; i++) {
      var fn = obj[names[i]];
      if (typeof fn !== 'function') continue;
      try {
        var result = args ? fn.apply(obj, args) : fn.call(obj);
        if (result == null) continue;
        var text = String(result).replace(/^\s+|\s+$/g, '');
        if (text) return text;
      } catch (ex) {}
    }
    return '';
  };
  var collectApis = function (win) {
    var seen = [];
    var push = function (obj) {
      if (obj && seen.indexOf(obj) < 0) seen.push(obj);
    };
    try {
      if (win.Asc) {
        push(win.Asc.editor);
        push(win.Asc.asc_docs_api);
      }
      push(win.editor);
      push(win.DE);
      push(win.PE);
      push(win.SSE);
      push(win.API);
      push(win.Api);
    } catch (ex) {}
    return seen;
  };

  function readExcelSelection(win) {
    const editor = win.Asc?.editor, types = win.Asc?.c_oAscSelectionType;
    if (!types || editor?.isCellEdited) return '';
    const type = editor?.asc_getCellInfo?.()?.asc_getSelectionType?.();
    if (type == null || ![types.RangeCells, types.RangeRow, types.RangeCol, types.RangeMax].includes(type)) return '';

    const sheet = editor.getJsApi?.()?.GetActiveSheet();
    const areas = sheet?.GetSelection()?.GetAreas();
    if (!areas) return '';
    const blocks = [];
    // 按最终文本大小控制开销；超限时放弃整次引用，避免把部分内容当作完整选区。
    let remaining = 1024 * 1024;
    for (let i = 1; i <= areas.GetCount(); i++) {
      const area = areas.GetItem(i);
      const height = area.GetRowsCount(), width = area.GetColumnsCount();
      let top = area.GetRow() - 1, left = area.GetCol() - 1;
      let bottom = top + height - 1, right = left + width - 1;
      const allRows = height === 1048576, allCols = width === 16384;
      const available = remaining - (blocks.length ? 2 : 0);
      if (!allRows && !allCols && height * width - 1 > available) return null;
      const cells = [];
      if (allRows) { top = Infinity; bottom = -1; }
      if (allCols) { left = Infinity; right = -1; }
      let textLength = 0;
      const visit = function (row, col) {
        const text = sheet.GetRangeByNumber(row, col).GetText();
        if (!text) return;
        if (allRows) { top = Math.min(top, row); bottom = Math.max(bottom, row); }
        if (allCols) { left = Math.min(left, col); right = Math.max(right, col); }
        textLength += text.length;
        if (textLength + (bottom - top + 1) * (right - left + 1) - 1 > available) return true;
        cells.push({ row, col, text });
      };
      if (height * width <= 4096) {
        for (let row = top; row <= bottom; row++) {
          for (let col = left; col <= right; col++) {
            if (visit(row, col)) return null;
          }
        }
      } else {
        // 9.4 的范围模型按行遍历有记录的单元格；对整列直接调用 GetText 会创建一百多万行。
        const modelRange = area.Ab;
        if (!modelRange || typeof modelRange.Nq !== 'function') return '';
        if (modelRange.Nq((_, row, col) => visit(row, col))) return null;
      }
      if (!cells.length) continue;

      const lines = [], emptyLine = '\t'.repeat(right - left);
      let index = 0;
      for (let row = top; row <= bottom; row++) {
        if (index === cells.length || cells[index].row !== row) {
          lines.push(emptyLine);
          continue;
        }
        const fields = new Array(right - left + 1).fill('');
        while (index < cells.length && cells[index].row === row) {
          const cell = cells[index++];
          fields[cell.col - left] = cell.text;
        }
        lines.push(fields.join('\t'));
      }
      const block = lines.join('\n');
      if (block.trim()) {
        remaining = available - block.length;
        blocks.push(block);
      }
    }
    return blocks.join('\n\n');
  }
  var isSpreadsheet = function (win) {
    try {
      return !!(win.SSE || typeof win.Asc?.editor?.asc_getCellInfo === 'function');
    } catch (ex) {}
    return false;
  };
  // 工作簿始终有一个活动格。只在用户完成网格选取时读取，工具栏、切表及后台预热不触发引用。
  var bindSpreadsheet = function (doc, win) {
    var grid = doc.getElementById('ws-canvas-outer');
    var editor = win.Asc?.editor;
    if (!grid || !editor?.asc_registerCallback || doc.documentElement.hasAttribute('data-doc-sheet-selection')) return;
    doc.documentElement.setAttribute('data-doc-sheet-selection', '1');
    var owner = {}, revision = 0, pointer = false, selectionKey = '';
    var send = function (action, data) {
      post(Object.assign({ type: 'document.spreadsheetSelection', action: action }, data));
    };
    var begin = function () {
      revision++;
      window.__docSheetSelectionOwner = owner;
      send('begin');
    };
    var dismiss = function () {
      revision++;
      pointer = false;
      selectionKey = '';
      if (window.__docSheetSelectionOwner === owner) {
        window.__docSheetSelectionOwner = null;
        send('dismiss');
      }
    };
    var show = function (point) {
      var token = revision;
      // 在编辑器完成 mouseup / keyup 后读取最终选区，反向拖选和 Shift 扩选同样适用。
      win.setTimeout(function () {
        if (token !== revision || window.__docSheetSelectionOwner !== owner) return;
        if (win.frameElement?.closest('.tab-pane:not(.active)')) return dismiss();
        var sheetGrid = doc.getElementById('ws-canvas-outer');
        if (!sheetGrid || !sheetGrid.getBoundingClientRect().width) return dismiss();
        var x, y, width = 1, height = 1;
        if (point) {
          x = point.clientX;
          y = point.clientY;
        } else {
          var bounds = doc.getElementById('editor_sdk')?.getBoundingClientRect();
          var cell = editor.asc_getActiveCellCoord?.();
          if (!bounds || !cell) return dismiss();
          x = bounds.left + cell.asc_getX();
          y = bounds.top + cell.asc_getY();
          width = Math.max(1, cell.asc_getWidth());
          height = Math.max(1, cell.asc_getHeight());
        }
        for (var current = win; current !== window; current = current.parent) {
          var frame = current.frameElement;
          if (!frame) return dismiss();
          var rect = frame.getBoundingClientRect();
          if (!rect.width || !rect.height || current.parent.getComputedStyle(frame).visibility === 'hidden') return dismiss();
          x += rect.left + frame.clientLeft;
          y += rect.top + frame.clientTop;
        }
        var text;
        try { text = readExcelSelection(win); } catch { return dismiss(); }
        if (text === null) send('tooLarge');
        else if (text) send('show', { text: text, x: x, y: y, w: width, h: height });
        else dismiss();
      }, 0);
    };
    var hasPointerEvents = typeof win.PointerEvent === 'function';
    doc.addEventListener(hasPointerEvents ? 'pointerdown' : 'mousedown', function (e) {
      if (e.button !== 0 || !e.target.closest?.('#ws-canvas-outer') || editor.isCellEdited) return dismiss();
      selectionKey = '';
      pointer = true;
      begin();
    }, true);
    win.addEventListener(hasPointerEvents ? 'pointerup' : 'mouseup', function (e) {
      if (!pointer || e.button !== 0) return;
      pointer = false;
      show(e);
    }, true);
    var isSelectionKey = function (e) {
      return ['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown', 'Home', 'End', 'PageUp', 'PageDown', 'Tab', 'Enter'].includes(e.key)
        || ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'a')
        || (e.key === ' ' && (e.shiftKey || e.ctrlKey));
    };
    doc.addEventListener('keydown', function (e) {
      if (['Shift', 'Control', 'Meta', 'Alt'].includes(e.key)) return;
      if (e.altKey || !isSelectionKey(e) || editor.isCellEdited
          || !(e.target.id === 'area_id' || e.target === doc.body || e.target.closest?.('#ws-canvas-outer'))) return dismiss();
      if (!selectionKey) begin();
      pointer = false;
      selectionKey = e.code || e.key;
    }, true);
    win.addEventListener('keyup', function (e) {
      if (selectionKey !== (e.code || e.key)) return;
      selectionKey = '';
      show(null);
    }, true);
    doc.addEventListener('wheel', dismiss, true);
    win.addEventListener('pointercancel', dismiss, true);
    editor.asc_registerCallback('asc_onActiveSheetChanged', dismiss);
    editor.asc_registerCallback('asc_onEditCell', function (state) {
      if (state === win.Asc.c_oAscCellEditorState.editStart) dismiss();
    });
  };
  var hookApi = function (api) {
    if (!api || api.__docSelHooked) return;
    try {
      if (api.wb && typeof api.wb.getWorksheet === 'function') return;
    } catch (ex) {}
    api.__docSelHooked = true;
    var onSel = function () { setTimeout(function () { report(false); }, 0); };
    if (typeof api.asc_registerCallback === 'function') {
      try { api.asc_registerCallback('asc_onSelectionEnd', onSel); } catch (ex) {}
    }
  };
  var readEditorText = function (win) {
    if (isSpreadsheet(win)) return '';
    var seen = collectApis(win);
    for (var i = 0; i < seen.length; i++) {
      var api = seen[i];
      hookApi(api);
      var text = tryCall(api, ['asc_GetSelectedText', 'GetSelectedText', 'pluginMethod_GetSelectedText']);
      if (!text) text = tryCall(api, ['asc_GetSelectedText', 'GetSelectedText'], [{ Numbering: true, Math: true, TableCellSeparator: '\t', TableRowSeparator: '\n' }]);
      if (text) return text;
    }
    return '';
  };
  var collect = function (win, ox, oy) {
    if (!win) return null;
    if (isSpreadsheet(win)) return null;
    var best = null;
    try {
      var t = readEditorText(win);
      if (t) {
        var last = window.__docSelLast;
        best = { text: t, x: last.x || ox, y: (last.y || oy) - 16, w: 8, h: 20 };
      }
    } catch (ex) {}
    try {
      var sel = win.getSelection && win.getSelection();
      if (sel && sel.rangeCount && String(sel.toString() || '').trim()) {
        var range = sel.getRangeAt(0);
        var rect = range.getBoundingClientRect();
        best = {
          text: String(sel.toString()).trim(),
          x: rect.left + ox,
          y: rect.top + oy,
          w: Math.max(1, rect.width),
          h: Math.max(1, rect.height)
        };
      }
    } catch (ex) {}
    try {
      var frames = win.document && win.document.querySelectorAll('iframe');
      if (frames) {
        for (var i = 0; i < frames.length; i++) {
          var frame = frames[i];
          if (frame.closest('.tab-pane:not(.active)')) continue;
          var nested = null;
          try { nested = frame.contentWindow; } catch (ex) {}
          if (!nested) continue;
          var fr = { left: 0, top: 0 };
          try { fr = frame.getBoundingClientRect(); } catch (ex) {}
          var child = collect(nested, ox + fr.left, oy + fr.top);
          if (child && child.text && (!best || child.text.length >= best.text.length)) best = child;
        }
      }
    } catch (ex) {}
    return best;
  };
  var report = function (forceDismiss) {
    var info = collect(window, 0, 0);
    if (info && info.text) {
      // 复制后面板关闭、编辑器重新获得焦点时会再次上报同一格，没有新的按下就不要弹。
      if (!window.__docOfficeArmed && info.text === window.__docOfficeLastPosted)
        return;
      window.__docOfficeLastPosted = info.text;
      window.__docOfficeLastText = info.text;
      window.__docOfficeArmed = false;
      post({
        type: 'document.textSelection',
        action: 'show',
        text: info.text,
        x: info.x,
        y: info.y,
        w: info.w,
        h: info.h
      });
      return;
    }
    if (forceDismiss || window.__docOfficeLastText) {
      window.__docOfficeLastText = '';
      window.__docOfficeArmed = false;
      post({ type: 'document.textSelection', action: 'dismiss' });
    }
  };
  var bind = function (doc, win) {
    if (!doc || !doc.documentElement) return;
    if (isSpreadsheet(win)) { bindSpreadsheet(doc, win); return; }
    if (doc.documentElement.getAttribute('data-doc-office') === '1') return;
    doc.documentElement.setAttribute('data-doc-office', '1');
    var onDown = function (e) {
      if (isSpreadsheet(win)) return;
      if (e.button != null && e.button !== 0) return;
      if (window.__docOfficeArmed) return;
      window.__docOfficeArmed = true;
      try {
        window.__docSelLast.x = e.clientX;
        window.__docSelLast.y = e.clientY;
      } catch (ex) {}
      post({ type: 'document.textSelection', action: 'begin' });
    };
    var onUp = function (e) {
      if (isSpreadsheet(win)) return;
      if (!window.__docOfficeArmed || window.__docOfficeReporting) return;
      window.__docOfficeReporting = true;
      try {
        window.__docSelLast.x = e.clientX;
        window.__docSelLast.y = e.clientY;
      } catch (ex) {}
      var tries = 0;
      var tick = function () {
        report(false);
        if (window.__docOfficeLastText) {
          window.__docOfficeReporting = false;
          return;
        }
        if (++tries < 12) {
          setTimeout(tick, 80);
          return;
        }
        report(true);
        window.__docOfficeReporting = false;
      };
      setTimeout(tick, 30);
    };
    doc.addEventListener('pointerdown', onDown, true);
    doc.addEventListener('mousedown', onDown, true);
    doc.addEventListener('pointerup', onUp, true);
    doc.addEventListener('mouseup', onUp, true);
  };
  var walk = function (win) {
    if (!win) return;
    try { bind(win.document, win); } catch (ex) {}
    try {
      var apis = isSpreadsheet(win) ? [] : collectApis(win);
      for (var a = 0; a < apis.length; a++) hookApi(apis[a]);
    } catch (ex) {}
    try {
      var frames = win.document && win.document.querySelectorAll('iframe');
      if (!frames) return;
      for (var i = 0; i < frames.length; i++) {
        try { walk(frames[i].contentWindow); } catch (ex) {}
      }
    } catch (ex) {}
  };
  walk(window);
  if (!window.__docOfficeTimer) {
    window.__docOfficeTimer = setInterval(function () {
      walk(window);
    }, 600);
  }
})();
