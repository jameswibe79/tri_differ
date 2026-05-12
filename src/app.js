(function () {
  "use strict";

  var INITIAL_VIEW_WINDOWS = 2;
  var MAX_TASKS = 24;
  var MIN_TEXT_LENGTH = 6;
  var TEXT_MATCH_LIMIT = 1200;
  var TEXT_LENGTH_BUCKET_SIZE = 8;
  var COMPARE_YIELD_EVERY = 128;
  var WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  var PX_PER_INCH = 96;
  var TWIPS_PER_INCH = 1440;
  var EMU_PER_INCH = 914400;
  var initialWindows = [
    { id: 0, docId: null },
    { id: 1, docId: null }
  ];
  var state = {
    docs: [],
    nextDocId: 0,
    tasks: [{ id: 0, name: "任务 1", windows: initialWindows, activeWindowId: 0 }],
    activeTaskId: 0,
    viewWindows: initialWindows,
    activeWindowId: 0,
    nextTaskId: 1,
    nextWindowId: 2,
    textThreshold: 0.78,
    imageThreshold: 10,
    textMatches: [],
    imageMatches: [],
    activeFilter: "all",
    activeMatchId: null,
    zoomMode: "fit",
    manualZoom: 0.75,
    fitZooms: Object.create(null),
    summaryExpanded: false,
    analysisStats: emptyAnalysisStats(),
    isBusy: false,
    notice: "",
    revision: 0,
    pendingAnalyze: false,
    leftRailCollapsed: false,
    rightRailCollapsed: false
  };

  var els = {};
  var analyzeTimer = null;
  var toastTimer = null;

  document.addEventListener("DOMContentLoaded", init);

  function init() {
    els.workspace = document.getElementById("workspace");
    els.toggleLeftRail = document.getElementById("toggleLeftRail");
    els.toggleRightRail = document.getElementById("toggleRightRail");
    els.fileSlots = document.getElementById("fileSlots");
    els.docsGrid = document.getElementById("docsGrid");
    els.summarySection = document.getElementById("summarySection");
    els.summaryCompact = document.getElementById("summaryCompact");
    els.summaryGrid = document.getElementById("summaryGrid");
    els.matchList = document.getElementById("matchList");
    els.matchCount = document.getElementById("matchCount");
    els.textThreshold = document.getElementById("textThreshold");
    els.textThresholdValue = document.getElementById("textThresholdValue");
    els.imageThreshold = document.getElementById("imageThreshold");
    els.imageThresholdValue = document.getElementById("imageThresholdValue");
    els.pageZoom = document.getElementById("pageZoom");
    els.zoomValue = document.getElementById("zoomValue");
    els.fitZoom = document.getElementById("fitZoom");
    els.runCompare = document.getElementById("runCompare");
    els.clearAll = document.getElementById("clearAll");
    els.exportIndex = document.getElementById("exportIndex");
    els.toggleSummary = document.getElementById("toggleSummary");
    els.filterTabs = document.getElementById("filterTabs");
    els.toast = document.getElementById("toast");

    if (!window.JSZip) {
      showToast("缺少 JSZip，无法读取 .docx");
    }

    els.textThreshold.addEventListener("input", function (event) {
      state.textThreshold = Number(event.target.value);
      els.textThresholdValue.textContent = Math.round(state.textThreshold * 100) + "%";
      bumpRevision();
      scheduleAnalyze();
    });

    els.imageThreshold.addEventListener("input", function (event) {
      state.imageThreshold = Number(event.target.value);
      els.imageThresholdValue.textContent = String(state.imageThreshold);
      bumpRevision();
      scheduleAnalyze();
    });

    els.pageZoom.addEventListener("input", function (event) {
      state.zoomMode = "manual";
      state.manualZoom = Number(event.target.value);
      applyZoomToPanes();
      updateZoomControls();
    });

    els.fitZoom.addEventListener("click", function () {
      state.zoomMode = "fit";
      scheduleFitZoom();
      updateZoomControls();
    });

    els.runCompare.addEventListener("click", function () {
      analyzeDocuments();
    });

    els.clearAll.addEventListener("click", function () {
      state.docs.forEach(function (doc) {
        if (doc) revokeDocUrls(doc);
      });
      state.docs = [];
      state.nextDocId = 0;
      resetTasks();
      state.fitZooms = Object.create(null);
      state.textMatches = [];
      state.imageMatches = [];
      state.analysisStats = emptyAnalysisStats();
      state.activeMatchId = null;
      bumpRevision();
      renderAll();
    });

    els.exportIndex.addEventListener("click", exportIndex);

    els.toggleLeftRail.addEventListener("click", function () {
      state.leftRailCollapsed = !state.leftRailCollapsed;
      renderLayoutState();
      if (state.zoomMode === "fit") scheduleFitZoom();
    });

    els.toggleRightRail.addEventListener("click", function () {
      state.rightRailCollapsed = !state.rightRailCollapsed;
      renderLayoutState();
      if (state.zoomMode === "fit") scheduleFitZoom();
    });

    els.toggleSummary.addEventListener("click", function () {
      state.summaryExpanded = !state.summaryExpanded;
      renderSummary();
    });

    els.filterTabs.addEventListener("click", function (event) {
      var button = event.target.closest("[data-filter]");
      if (!button) return;
      state.activeFilter = button.dataset.filter;
      state.activeMatchId = null;
      renderMatches();
    });

    window.addEventListener("resize", function () {
      if (state.zoomMode === "fit") scheduleFitZoom();
    });

    renderAll();
  }

  function renderAll() {
    renderLayoutState();
    renderFileSlots();
    renderSummary();
    renderDocs();
    renderMatches();
    updateControls();
    updateZoomControls();
  }

  function renderLayoutState() {
    if (!els.workspace) return;
    els.workspace.classList.toggle("is-left-collapsed", state.leftRailCollapsed);
    els.workspace.classList.toggle("is-right-collapsed", state.rightRailCollapsed);
    if (els.toggleLeftRail) {
      els.toggleLeftRail.textContent = state.leftRailCollapsed ? "文件" : "隐藏";
      els.toggleLeftRail.setAttribute("aria-expanded", state.leftRailCollapsed ? "false" : "true");
      els.toggleLeftRail.title = state.leftRailCollapsed ? "显示左边栏" : "隐藏左边栏";
    }
    if (els.toggleRightRail) {
      els.toggleRightRail.textContent = state.rightRailCollapsed ? "索引" : "隐藏";
      els.toggleRightRail.setAttribute("aria-expanded", state.rightRailCollapsed ? "false" : "true");
      els.toggleRightRail.title = state.rightRailCollapsed ? "显示右边栏" : "隐藏右边栏";
    }
  }

  function renderFileSlots() {
    normalizeViewWindows();
    var html = [
      '<div class="file-add-row">',
      '  <label class="file-add-button" for="addDocFiles">添加 Word</label>',
      '  <input id="addDocFiles" class="file-input sr-only" data-add-docs type="file" multiple accept=".docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document" />',
      "</div>"
    ].join("");

    html += renderTaskManager();
    html += renderWindowPicker();
    html += renderFileDirectory();
    els.fileSlots.innerHTML = html;

    els.fileSlots.querySelectorAll("[data-add-docs]").forEach(function (input) {
      input.addEventListener("change", function (event) {
        var files = event.target.files;
        if (files && files.length) addFiles(files);
        event.target.value = "";
      });
    });

    els.fileSlots.querySelectorAll("[data-pane-select]").forEach(function (select) {
      select.addEventListener("change", function () {
        setWindowDoc(Number(select.dataset.windowId), select.value === "" ? null : Number(select.value));
      });
    });

    els.fileSlots.querySelectorAll("[data-select-window]").forEach(function (button) {
      button.addEventListener("click", function () {
        selectActiveWindow(Number(button.dataset.selectWindow), true);
      });
    });

    els.fileSlots.querySelectorAll("[data-activate-task]").forEach(function (button) {
      button.addEventListener("click", function () {
        activateTask(Number(button.dataset.activateTask));
      });
    });

    els.fileSlots.querySelectorAll("[data-add-task]").forEach(function (button) {
      button.addEventListener("click", addTask);
    });

    els.fileSlots.querySelectorAll("[data-remove-task]").forEach(function (button) {
      button.addEventListener("click", function () {
        removeTask(Number(button.dataset.removeTask));
      });
    });

    els.fileSlots.querySelectorAll("[data-file-doc]").forEach(function (button) {
      button.addEventListener("dblclick", function () {
        openDocInActiveWindow(Number(button.dataset.fileDoc));
      });
      button.addEventListener("keydown", function (event) {
        if (event.key === "Enter") openDocInActiveWindow(Number(button.dataset.fileDoc));
      });
    });

    els.fileSlots.querySelectorAll("[data-clear-doc]").forEach(function (button) {
      button.addEventListener("click", function () {
        removeDoc(Number(button.dataset.clearDoc));
      });
    });
  }

  function renderTaskManager() {
    return (
      '<div class="task-panel">' +
      '  <div class="task-head">' +
      "    <span>任务</span>" +
      '    <button class="slot-action task-add-action" type="button" data-add-task>新建任务</button>' +
      "  </div>" +
      '  <div class="task-list">' +
      state.tasks
        .map(function (task) {
          var active = task.id === state.activeTaskId ? " is-active" : "";
          return (
            '<div class="task-row' +
            active +
            '">' +
            '<button class="task-main" type="button" data-activate-task="' +
            task.id +
            '">' +
            "<span>" +
            escapeHtml(task.name) +
            "</span>" +
            "<small>" +
            escapeHtml(taskSummary(task)) +
            "</small>" +
            "</button>" +
            (state.tasks.length > 1
              ? '<button class="task-remove" type="button" data-remove-task="' + task.id + '">×</button>'
              : "") +
            "</div>"
          );
        })
        .join("") +
      "  </div>" +
      "</div>"
    );
  }

  function taskSummary(task) {
    var names = task.windows
      .map(function (win) {
        var doc = getDocById(win.docId);
        return doc ? doc.name : "";
      })
      .filter(Boolean);
    return names.length ? names.join(" / ") : "空窗口组";
  }

  function renderWindowPicker() {
    var task = getActiveTask();
    return (
      '<div class="window-picker">' +
      '<div class="window-picker-head"><span>当前窗口</span><span>' +
      escapeHtml(task ? task.name : "任务") +
      "</span></div>" +
      compareWindows()
        .map(function (win, paneIndex) {
          var doc = getDocById(win.docId);
          var selected = win.id === state.activeWindowId ? " is-selected" : "";
          var linkClass = " is-window-" + windowLetter(paneIndex).toLowerCase();
          return (
            '<div class="compare-slot' +
            selected +
            linkClass +
            '" data-window-row="' +
            win.id +
            '">' +
            '<button class="window-select-button" type="button" data-select-window="' +
            win.id +
            '">' +
            '<span class="compare-slot-label">' +
            windowLetter(paneIndex) +
            "</span>" +
            '<span class="window-doc-name">' +
            escapeHtml(doc ? doc.name : "空窗口") +
            "</span>" +
            (win.id === state.activeWindowId ? '<span class="window-current">当前</span>' : "") +
            "</button>" +
            renderWindowSelect(win) +
            "</div>"
          );
        })
        .join("") +
      "</div>"
    );
  }

  function renderWindowSelect(win) {
    if (!state.docs.length) {
      return '<div class="pane-select empty-select">无文档</div>';
    }
    var doc = getDocById(win.docId);
    return (
      '<select class="pane-select" data-pane-select data-window-id="' +
      win.id +
      '">' +
      '<option value=""' +
      (!doc ? " selected" : "") +
      ">空窗口</option>" +
      state.docs
        .map(function (item) {
          return (
            '<option value="' +
            item.index +
            '"' +
            (doc && doc.index === item.index ? " selected" : "") +
            ">" +
            escapeHtml(docLabel(item.index) + " · " + item.name) +
            "</option>"
          );
        })
        .join("") +
      "</select>"
    );
  }

  function renderFileDirectory() {
    if (!state.docs.length) {
      return '<div class="directory-panel"><div class="empty-state compact">还没有文档</div></div>';
    }
    return (
      '<div class="directory-panel">' +
      '  <div class="directory-head"><span>文件目录</span><span>' +
      state.docs.length +
      " 个</span></div>" +
      '  <div class="file-tree">' +
      '    <div class="tree-root">本地文档</div>' +
      state.docs.map(renderFileNode).join("") +
      "  </div>" +
      "</div>"
    );
  }

  function renderFileNode(doc) {
    var windowIndex = windowIndexByDoc(doc.index);
    var activeWin = getWindowById(state.activeWindowId);
    var classes = ["file-node"];
    if (doc.error) classes.push("is-error");
    else if (doc.isLoading) classes.push("is-loading");
    else classes.push("is-loaded");
    if (windowIndex !== -1) classes.push("is-open-file");
    if (windowIndex !== -1) classes.push("is-window-" + windowLetter(windowIndex).toLowerCase());
    if (activeWin && activeWin.docId === doc.index) classes.push("is-current-file");
    var meta = doc.error ? doc.error : formatDocStats(doc);
    var linkText = windowIndex !== -1 ? "窗口 " + windowLetter(windowIndex) + " · " : "";
    if (activeWin && activeWin.docId === doc.index) linkText = "当前" + linkText;
    var badge = windowIndex !== -1 ? '<span class="file-node-badge">' + windowLetter(windowIndex) + "</span>" : "";
    return (
      '<div class="file-node-row">' +
      '<button class="' +
      classes.join(" ") +
      '" type="button" data-file-doc="' +
      doc.index +
      '" title="' +
      escapeHtml(doc.name) +
      '">' +
      '<span class="file-node-icon">DOCX</span>' +
      '<span class="file-node-copy">' +
      '<span class="file-node-name">' +
      escapeHtml(doc.name) +
      "</span>" +
      '<span class="file-node-meta">' +
      escapeHtml(linkText + docLabel(doc.index) + " · " + meta) +
      "</span>" +
      "</span>" +
      badge +
      "</button>" +
      '<button class="tree-remove" type="button" data-clear-doc="' +
      doc.index +
      '">移除</button>' +
      "</div>"
    );
  }

  function renderSummary() {
    var loadedDocs = getLoadedDocs();
    var visibleMatches = getCurrentMatches();
    var totals = loadedDocs.reduce(
      function (acc, doc) {
        acc.paragraphs += doc.paragraphs.length;
        acc.sentences += doc.sentences.length;
        acc.images += doc.images.length;
        return acc;
      },
      { paragraphs: 0, sentences: 0, images: 0 }
    );
    var allMatches = state.textMatches.length + state.imageMatches.length;
    var statsTotal = state.analysisStats.textComparisons + state.analysisStats.imageComparisons;
    var statsNaive = state.analysisStats.textNaivePairs + state.analysisStats.imageNaivePairs;
    var stats = [
      ["文档", loadedDocs.length],
      ["任务", state.tasks.length],
      ["窗口", expandedLoadedWindows().length + "/" + compareWindows().length],
      ["段落", totals.paragraphs],
      ["语句", totals.sentences],
      ["图片", totals.images],
      ["文本项", state.textMatches.length],
      ["图片项", state.imageMatches.length],
      ["实算", formatCount(statsTotal)],
      ["全量", formatCount(statsNaive)],
      ["当前索引", visibleMatches.length],
      ["总索引", allMatches]
    ];

    els.summarySection.classList.toggle("is-expanded", state.summaryExpanded);
    els.summarySection.classList.toggle("is-collapsed", !state.summaryExpanded);
    els.toggleSummary.textContent = state.summaryExpanded ? "收起" : "展开";
    els.summaryCompact.innerHTML = [
      compactStat("文档", loadedDocs.length),
      compactStat("索引", visibleMatches.length),
      compactStat("图片", totals.images)
    ].join("");

    els.summaryGrid.innerHTML = stats
      .map(function (item) {
        return (
          '<div class="summary-stat">' +
          '<span class="stat-value">' +
          escapeHtml(String(item[1])) +
          "</span>" +
          '<span class="stat-label">' +
          escapeHtml(item[0]) +
          "</span>" +
          "</div>"
        );
      })
      .join("");
  }

  function compactStat(label, value) {
    return (
      '<div class="compact-stat">' +
      '<span>' +
      escapeHtml(String(value)) +
      "</span>" +
      '<small>' +
      escapeHtml(label) +
      "</small>" +
      "</div>"
    );
  }

  function formatCount(value) {
    var count = Number(value) || 0;
    if (count >= 1000000) return Math.round(count / 100000) / 10 + "M";
    if (count >= 1000) return Math.round(count / 100) / 10 + "K";
    return String(count);
  }

  function renderDocs() {
    normalizeViewWindows();
    var markerSets = buildMarkerSets();
    var windows = expandedWindows();
    els.docsGrid.dataset.windowCount = String(windows.length);
    els.docsGrid.innerHTML = windows
      .map(function (win, paneIndex) {
        var doc = getDocById(win.docId);
        return doc ? renderDoc(doc, markerSets, paneIndex, win) : renderEmptyDoc(paneIndex, win);
      })
      .join("");
    bindDocPaneSelection();
    updateActiveWindowStyles();
    if (state.zoomMode === "fit") {
      scheduleFitZoom();
    } else {
      applyZoomToPanes();
    }
  }

  function bindDocPaneSelection() {
    Array.prototype.forEach.call(els.docsGrid.querySelectorAll(".doc-pane"), function (pane) {
      pane.addEventListener("click", function () {
        selectActiveWindow(Number(pane.dataset.windowId), true);
      });
    });
  }

  function updateActiveWindowStyles() {
    Array.prototype.forEach.call(document.querySelectorAll("[data-window-row]"), function (row) {
      row.classList.toggle("is-selected", Number(row.dataset.windowRow) === state.activeWindowId);
    });
    Array.prototype.forEach.call(els.docsGrid.querySelectorAll(".doc-pane"), function (pane) {
      pane.classList.toggle("is-selected", Number(pane.dataset.windowId) === state.activeWindowId);
    });
  }

  function renderEmptyDoc(paneIndex, win) {
    var selected = win.id === state.activeWindowId ? " is-selected" : "";
    return [
      '<article class="doc-pane' + selected + '" data-pane="' + paneIndex + '" data-window-id="' + win.id + '">',
      '  <header class="doc-header">',
      '    <div class="doc-label">',
      '      <span class="doc-title">' + windowLabel(paneIndex) + "</span>",
      '      <span class="doc-chip">空</span>',
      "    </div>",
      '    <div class="doc-stats"><span>0 段</span><span>0 图</span></div>',
      "  </header>",
      '  <div class="doc-body">',
      '    <div class="empty-doc">从左侧选择文档放入' + windowLabel(paneIndex) + "</div>",
      "  </div>",
      "</article>"
    ].join("");
  }

  function renderDoc(doc, markerSets, paneIndex, win) {
    var body = renderWordPages(doc, markerSets);
    var selected = win.id === state.activeWindowId ? " is-selected" : "";

    if (doc.isLoading) {
      body = '<div class="empty-doc">正在读取 ' + escapeHtml(doc.name) + "</div>";
    } else if (doc.error) {
      body = '<div class="empty-doc error-doc">' + escapeHtml(doc.error) + "</div>";
    }

    if (!body) {
      body = '<div class="empty-doc">未提取到正文</div>';
    }

    return [
      '<article class="doc-pane' +
        selected +
        '" data-doc="' +
        doc.index +
        '" data-pane="' +
        paneIndex +
        '" data-window-id="' +
        win.id +
        '" data-page-width="' +
        Math.round((doc.page || defaultPageSettings()).widthPx) +
        '" data-page-height="' +
        Math.round((doc.page || defaultPageSettings()).heightPx) +
        '">',
      '  <header class="doc-header">',
      '    <div class="doc-label">',
      '      <span class="doc-title" title="' + escapeHtml(doc.name) + '">' + escapeHtml(doc.name) + "</span>",
      '      <span class="doc-chip">' + windowLabel(paneIndex) + " · " + escapeHtml(docLabel(doc.index)) + "</span>",
      "    </div>",
      '    <div class="doc-stats">',
      "      <span>" + doc.paragraphs.length + " 段</span>",
      "      <span>" + doc.sentences.length + " 句</span>",
      "      <span>" + doc.images.length + " 图</span>",
      "    </div>",
      "  </header>",
      '  <div class="doc-body word-doc-body">' + body + "</div>",
      "</article>"
    ].join("");
  }

  function renderWordPages(doc, markerSets) {
    var elements = doc.elements || [];
    if (!elements.length) return "";
    var pages = splitElementsIntoPages(elements);
    return (
      '<div class="word-pages" style="--doc-zoom:' + getDocZoom(doc.index) + '">' +
      pages
        .map(function (pageElements, index) {
          return (
            '<section class="word-page" aria-label="第 ' +
            (index + 1) +
            ' 页" style="' +
            escapeHtml(pageStyleToCss(doc.page)) +
            '">' +
            '<div class="word-page-content">' +
            pageElements
              .map(function (element) {
                return renderWordElement(element, markerSets);
              })
              .join("") +
            "</div>" +
            "</section>"
          );
        })
        .join("") +
      "</div>"
    );
  }

  function splitElementsIntoPages(elements) {
    var pages = [[]];
    elements.forEach(function (element) {
      if (elementPageBreakBefore(element) && pages[pages.length - 1].length) {
        pages.push([]);
      }
      pages[pages.length - 1].push(element);
      if (elementPageBreakAfter(element)) {
        pages.push([]);
      }
    });
    return pages.filter(function (page, index) {
      return page.length || index === 0;
    });
  }

  function elementPageBreakBefore(element) {
    return element && element.type === "paragraph" && element.paragraph.style.pageBreakBefore;
  }

  function elementPageBreakAfter(element) {
    return element && element.type === "paragraph" && element.paragraph.pageBreakAfter;
  }

  function renderWordElement(element, markerSets) {
    if (element.type === "table") return renderWordTable(element, markerSets);
    return renderWordParagraph(element.paragraph, markerSets);
  }

  function renderWordParagraph(paragraph, markerSets) {
    var paragraphHasTextMatch = paragraph.sentences.some(function (sentence) {
      return markerSets.sentences.has(sentence.id);
    });
    var paragraphHasImageMatch = paragraph.images.some(function (image) {
      return markerSets.images.has(image.id);
    });
    var paragraphIsActive =
      paragraph.sentences.some(function (sentence) {
        return markerSets.activeSentences.has(sentence.id);
      }) ||
      paragraph.images.some(function (image) {
        return markerSets.activeImages.has(image.id);
      });
    var classes = ["word-paragraph"];
    if (paragraphHasTextMatch) classes.push("has-match");
    if (paragraphHasImageMatch) classes.push("has-image-match");
    if (paragraphIsActive) classes.push("is-active");
    var content = renderParagraphTokens(paragraph, markerSets);
    if (!content) content = '<span class="word-empty-line">&nbsp;</span>';
    return (
      '<p id="' +
      paragraphDomId(paragraph.id) +
      '" class="' +
      classes.join(" ") +
      '" style="' +
      escapeHtml(paragraphStyleToCss(paragraph.style)) +
      '">' +
      content +
      "</p>"
    );
  }

  function renderParagraphTokens(paragraph, markerSets) {
    var seenSentenceIds = new Set();
    return paragraph.tokens
      .map(function (token) {
        if (token.kind === "image") {
          return renderWordImage(token.image, markerSets);
        }
        if (token.kind === "break" || token.kind === "pageBreak") {
          return "<br />";
        }
        if (token.kind !== "text") return "";
        return renderTextToken(token, paragraph.sentences, markerSets, seenSentenceIds);
      })
      .join("");
  }

  function renderTextToken(token, sentences, markerSets, seenSentenceIds) {
    var html = "";
    var localOffset = 0;
    while (localOffset < token.text.length) {
      var absoluteOffset = token.start + localOffset;
      var sentence = sentenceAtOffset(sentences, absoluteOffset);
      var nextOffset = sentence
        ? Math.min(token.end, sentence.end)
        : Math.min(token.end, nextSentenceBoundary(sentences, absoluteOffset));
      if (nextOffset <= absoluteOffset) nextOffset = absoluteOffset + 1;
      var chunk = token.text.slice(localOffset, localOffset + nextOffset - absoluteOffset);
      html += renderTextChunk(chunk, token.style, sentence, markerSets, seenSentenceIds);
      localOffset += chunk.length;
    }
    return html;
  }

  function renderTextChunk(chunk, runStyle, sentence, markerSets, seenSentenceIds) {
    var classes = [];
    var id = "";
    if (sentence) {
      classes.push("sentence");
      if (markerSets.sentences.has(sentence.id)) classes.push("has-match");
      if (markerSets.activeSentences.has(sentence.id)) classes.push("is-active");
      if (!seenSentenceIds.has(sentence.id)) {
        id = sentenceDomId(sentence.id);
        seenSentenceIds.add(sentence.id);
      }
    }
    var style = runStyleToCss(runStyle);
    if (!classes.length && !style) return escapeHtml(chunk);
    return (
      '<span' +
      (id ? ' id="' + id + '"' : "") +
      (classes.length ? ' class="' + classes.join(" ") + '"' : "") +
      (style ? ' style="' + escapeHtml(style) + '"' : "") +
      ">" +
      escapeHtml(chunk) +
      "</span>"
    );
  }

  function renderWordImage(image, markerSets) {
    var classes = ["word-image", "image-card"];
    if (markerSets.images.has(image.id)) classes.push("has-match");
    if (markerSets.activeImages.has(image.id)) classes.push("is-active");
    return (
      '<span id="' +
      imageDomId(image.id) +
      '" class="' +
      classes.join(" ") +
      '">' +
      '<img src="' +
      image.url +
      '" alt="' +
      escapeHtml(image.name) +
      '" style="' +
      escapeHtml(imageDisplayStyleToCss(image)) +
      '" />' +
      "</span>"
    );
  }

  function renderWordTable(element, markerSets) {
    var rows = element.rows
      .map(function (row) {
        return (
          "<tr>" +
          row.cells
            .map(function (cell) {
              return (
                '<td class="word-cell" colspan="' +
                cell.colSpan +
                '" style="' +
                escapeHtml(tableCellStyleToCss(cell.style)) +
                '">' +
                cell.elements
                  .map(function (child) {
                    return renderWordElement(child, markerSets);
                  })
                  .join("") +
                "</td>"
              );
            })
            .join("") +
          "</tr>"
        );
      })
      .join("");
    return '<table class="word-table" style="' + escapeHtml(tableStyleToCss(element.style)) + '"><tbody>' + rows + "</tbody></table>";
  }

  function sentenceAtOffset(sentences, offset) {
    for (var i = 0; i < sentences.length; i += 1) {
      if (offset >= sentences[i].start && offset < sentences[i].end) return sentences[i];
    }
    return null;
  }

  function nextSentenceBoundary(sentences, offset) {
    for (var i = 0; i < sentences.length; i += 1) {
      if (sentences[i].start > offset) return sentences[i].start;
    }
    return Infinity;
  }

  function pageStyleToCss(page) {
    var settings = page || defaultPageSettings();
    return styleObjectToString({
      "--page-width": roundedPx(settings.widthPx),
      "--page-height": roundedPx(settings.heightPx),
      "--page-margin-top": roundedPx(settings.marginTopPx),
      "--page-margin-right": roundedPx(settings.marginRightPx),
      "--page-margin-bottom": roundedPx(settings.marginBottomPx),
      "--page-margin-left": roundedPx(settings.marginLeftPx)
    });
  }

  function paragraphStyleToCss(style) {
    return styleObjectToString({
      "text-align": style.textAlign,
      "margin-top": nullablePx(style.marginTopPx),
      "margin-right": nullablePx(style.marginRightPx),
      "margin-bottom": nullablePx(style.marginBottomPx),
      "margin-left": nullablePx(style.marginLeftPx),
      "text-indent": nullablePx(style.textIndentPx),
      "line-height": style.lineHeight
    });
  }

  function runStyleToCss(style) {
    if (!style) return "";
    return styleObjectToString({
      "font-weight": style.bold ? "700" : "",
      "font-style": style.italic ? "italic" : "",
      "text-decoration": style.underline ? "underline" : "",
      color: style.color,
      "background-color": style.backgroundColor,
      "font-size": style.fontSize,
      "font-family": style.fontFamily,
      "vertical-align": style.verticalAlign
    });
  }

  function imageDisplayStyleToCss(image) {
    return styleObjectToString({
      width: nullablePx(image.displayWidth || 0),
      height: nullablePx(image.displayHeight || 0)
    });
  }

  function tableStyleToCss(style) {
    return styleObjectToString({
      width: style.width,
      "margin-left": nullablePx(style.marginLeftPx),
      "margin-right": nullablePx(style.marginRightPx)
    });
  }

  function tableCellStyleToCss(style) {
    return styleObjectToString({
      width: style.width,
      "background-color": style.backgroundColor,
      "vertical-align": style.verticalAlign,
      "padding-top": nullablePx(style.paddingTopPx),
      "padding-right": nullablePx(style.paddingRightPx),
      "padding-bottom": nullablePx(style.paddingBottomPx),
      "padding-left": nullablePx(style.paddingLeftPx)
    });
  }

  function styleObjectToString(style) {
    return Object.keys(style)
      .filter(function (key) {
        return style[key] !== "" && style[key] !== null && style[key] !== undefined;
      })
      .map(function (key) {
        return key + ":" + style[key];
      })
      .join(";");
  }

  function nullablePx(value) {
    return value || value === 0 ? roundedPx(value) : "";
  }

  function roundedPx(value) {
    return Math.round(value * 100) / 100 + "px";
  }

  function renderMatches() {
    var allMatches = getVisibleMatches();
    var currentDocs = currentVisibleDocs();
    els.matchCount.textContent = String(getCurrentMatches().length);
    els.filterTabs.querySelectorAll("[data-filter]").forEach(function (button) {
      button.classList.toggle("is-active", button.dataset.filter === state.activeFilter);
    });

    if (state.isBusy && !getCurrentMatches().length) {
      els.matchList.innerHTML = '<div class="loading-state">正在对比</div>';
      return;
    }

    if (!getLoadedDocs().length) {
      els.matchList.innerHTML = '<div class="empty-state">未选择文档</div>';
      return;
    }

    if (currentDocs.length < 2) {
      els.matchList.innerHTML = '<div class="empty-state">当前窗口至少需要两份文档</div>';
      return;
    }

    if (!allMatches.length) {
      els.matchList.innerHTML = '<div class="empty-state">当前窗口暂无符合阈值的雷同项</div>';
      return;
    }

    els.matchList.innerHTML = allMatches
      .map(function (match) {
        return match.type === "text" ? renderTextMatch(match) : renderImageMatch(match);
      })
      .join("");

    els.matchList.querySelectorAll("[data-match-id]").forEach(function (button) {
      button.addEventListener("click", function () {
        activateMatch(button.dataset.matchId);
      });
    });
  }

  function renderTextMatch(match) {
    var active = state.activeMatchId === match.id ? " is-active" : "";
    return [
      '<button class="match-item' + active + '" type="button" data-type="text" data-match-id="' + match.id + '">',
      '  <div class="match-head">',
      '    <span class="match-kind">文本</span>',
      '    <span class="match-score">' + Math.round(match.score * 100) + "%</span>",
      "  </div>",
      '  <div class="match-route">' + routeLabel(match.a.docIndex, match.b.docIndex) + '<span>段落 ' + (match.a.paragraphIndex + 1) + " / " + (match.b.paragraphIndex + 1) + "</span></div>",
      '  <div class="match-snippets">',
      '    <div class="snippet">' + escapeHtml(match.a.text) + "</div>",
      '    <div class="snippet">' + escapeHtml(match.b.text) + "</div>",
      "  </div>",
      "</button>"
    ].join("");
  }

  function renderImageMatch(match) {
    var active = state.activeMatchId === match.id ? " is-active" : "";
    var scoreText = match.exact ? "完全一致" : "相近 " + Math.round(match.score * 100) + "%";
    return [
      '<button class="match-item' + active + '" type="button" data-type="image" data-match-id="' + match.id + '">',
      '  <div class="match-head">',
      '    <span class="match-kind">图片</span>',
      '    <span class="match-score">' + escapeHtml(scoreText) + "</span>",
      "  </div>",
      '  <div class="match-route">' + routeLabel(match.a.docIndex, match.b.docIndex) + '<span>距离 ' + match.distance + "</span></div>",
      '  <div class="thumb-pair">',
      '    <img src="' + match.a.url + '" alt="' + escapeHtml(match.a.name) + '" />',
      '    <img src="' + match.b.url + '" alt="' + escapeHtml(match.b.name) + '" />',
      "  </div>",
      "</button>"
    ].join("");
  }

  function updateControls() {
    var ready = getLoadedDocs().length >= 2 && !state.isBusy;
    els.runCompare.disabled = !ready;
    els.exportIndex.disabled = state.textMatches.length + state.imageMatches.length === 0;
    els.clearAll.disabled = state.docs.length === 0;
  }

  function updateZoomControls() {
    var zoom = currentVisibleZoom();
    els.pageZoom.value = String(Math.round(zoom * 20) / 20);
    els.zoomValue.textContent = state.zoomMode === "fit" ? "适合页" : Math.round(state.manualZoom * 100) + "%";
    els.fitZoom.disabled = state.zoomMode === "fit";
  }

  function scheduleFitZoom() {
    requestAnimationFrame(function () {
      updateFitZooms();
      applyZoomToPanes();
      updateZoomControls();
    });
  }

  function updateFitZooms() {
    if (state.zoomMode !== "fit") return;
    Array.prototype.forEach.call(els.docsGrid.querySelectorAll(".doc-pane[data-doc]"), function (pane) {
      var docId = Number(pane.dataset.doc);
      var body = pane.querySelector(".doc-body");
      var pageWidth = Number(pane.dataset.pageWidth) || defaultPageSettings().widthPx;
      var pageHeight = Number(pane.dataset.pageHeight) || defaultPageSettings().heightPx;
      if (!body || !pageWidth || !pageHeight) return;
      var availableWidth = Math.max(120, body.clientWidth - 36);
      var availableHeight = Math.max(160, body.clientHeight - 36);
      var scale = Math.min(availableWidth / pageWidth, availableHeight / pageHeight, 1);
      state.fitZooms[docId] = clampZoom(scale);
    });
  }

  function applyZoomToPanes() {
    Array.prototype.forEach.call(els.docsGrid.querySelectorAll(".doc-pane[data-doc]"), function (pane) {
      var docId = Number(pane.dataset.doc);
      var pages = pane.querySelector(".word-pages");
      if (pages) pages.style.setProperty("--doc-zoom", getDocZoom(docId));
    });
  }

  function getDocZoom(docId) {
    if (state.zoomMode === "manual") return clampZoom(state.manualZoom);
    return clampZoom(state.fitZooms[docId] || 0.62);
  }

  function currentVisibleZoom() {
    var ids = expandedWindows()
      .map(function (win) {
        return win.docId;
      })
      .filter(function (id) {
        return getDocById(id);
      });
    if (!ids.length) return state.manualZoom;
    var total = ids.reduce(function (sum, id) {
      return sum + getDocZoom(id);
    }, 0);
    return total / ids.length;
  }

  function clampZoom(value) {
    return Math.max(0.2, Math.min(1.25, Number(value) || 0.75));
  }

  async function addFiles(fileList) {
    var files = Array.prototype.slice.call(fileList || []);
    for (var i = 0; i < files.length; i += 1) {
      await addFile(files[i]);
    }
  }

  async function addFile(file) {
    if (!/\.docx$/i.test(file.name)) {
      showToast("请选择 .docx 文件");
      return;
    }

    var docId = state.nextDocId;
    state.nextDocId += 1;
    state.docs.push({
      index: docId,
      name: file.name,
      size: file.size,
      paragraphs: [],
      sentences: [],
      images: [],
      elements: [],
      error: "",
      isLoading: true
    });
    ensureVisibleDoc(docId);
    clearMatches();
    bumpRevision();
    renderAll();

    try {
      replaceDoc(docId, await parseDocx(file, docId));
      bumpRevision();
      showToast("已读取 " + file.name);
      renderAll();
      scheduleAnalyze();
    } catch (error) {
      replaceDoc(docId, {
        index: docId,
        name: file.name,
        size: file.size,
        paragraphs: [],
        sentences: [],
        images: [],
        elements: [],
        error: error && error.message ? error.message : "读取失败"
      });
      bumpRevision();
      renderAll();
      showToast("读取失败：" + getDocById(docId).error);
    }
  }

  async function parseDocx(file, index) {
    if (!window.JSZip) throw new Error("JSZip 未加载");
    var buffer = await file.arrayBuffer();
    var zip = await window.JSZip.loadAsync(buffer);
    var documentEntry = zip.file("word/document.xml");
    if (!documentEntry) throw new Error("缺少 word/document.xml");

    var documentXml = await documentEntry.async("text");
    var xml = parseXml(documentXml);
    var rels = await loadDocumentRelationships(zip);
    var body = firstNodeByLocalName(xml, "body");
    if (!body) throw new Error("缺少 w:body");
    var context = {
      zip: zip,
      rels: rels,
      docIndex: index,
      paragraphs: [],
      sentences: [],
      images: [],
      mediaCache: Object.create(null)
    };
    var elements = await parseContentElements(body, context);

    return {
      index: index,
      name: file.name,
      size: file.size,
      paragraphs: context.paragraphs,
      sentences: context.sentences,
      images: context.images,
      elements: elements,
      page: parsePageSettings(body),
      error: ""
    };
  }

  async function loadDocumentRelationships(zip) {
    var rels = {};
    var entry = zip.file("word/_rels/document.xml.rels");
    if (!entry) return rels;
    var xml = parseXml(await entry.async("text"));
    getNodesByLocalName(xml, "Relationship").forEach(function (node) {
      var id = node.getAttribute("Id");
      var target = node.getAttribute("Target");
      var type = node.getAttribute("Type") || "";
      if (!id || !target) return;
      if (type.indexOf("/image") === -1 && target.indexOf("media/") === -1) return;
      rels[id] = normalizeZipPath("word", target);
    });
    return rels;
  }

  async function parseContentElements(container, context) {
    var elements = [];
    var children = elementChildren(container);
    for (var i = 0; i < children.length; i += 1) {
      var child = children[i];
      var name = localName(child);
      if (name === "p") {
        elements.push(await parseParagraphElement(child, context));
      } else if (name === "tbl") {
        elements.push(await parseTableElement(child, context));
      } else if (name !== "sectPr") {
        elements = elements.concat(await parseContentElements(child, context));
      }
    }
    return elements;
  }

  async function parseParagraphElement(node, context) {
    var paragraph = {
      id: "d" + context.docIndex + "-p" + context.paragraphs.length,
      docIndex: context.docIndex,
      index: context.paragraphs.length,
      text: "",
      rawText: "",
      tokens: [],
      style: parseParagraphStyle(node),
      sentences: [],
      images: [],
      pageBreakAfter: false
    };
    var tokenResult = await extractParagraphTokens(node, context, paragraph);
    paragraph.rawText = tokenResult.rawText;
    paragraph.tokens = tokenResult.tokens;
    paragraph.pageBreakAfter = tokenResult.pageBreakAfter;
    paragraph.text = normalizeDisplayText(paragraph.rawText);

    splitSentenceRanges(paragraph.rawText).forEach(function (range, sentenceIndex) {
      var sentence = {
        id: paragraph.id + "-s" + sentenceIndex,
        docIndex: context.docIndex,
        paragraphId: paragraph.id,
        paragraphIndex: paragraph.index,
        index: sentenceIndex,
        text: range.text,
        normalized: normalizeForCompare(range.text),
        start: range.start,
        end: range.end
      };
      paragraph.sentences.push(sentence);
      context.sentences.push(sentence);
    });

    context.paragraphs.push(paragraph);
    return { type: "paragraph", paragraph: paragraph };
  }

  async function parseTableElement(node, context) {
    var rows = [];
    var rowNodes = directChildrenByLocalName(node, "tr");
    for (var i = 0; i < rowNodes.length; i += 1) {
      var row = { cells: [] };
      var cellNodes = directChildrenByLocalName(rowNodes[i], "tc");
      for (var j = 0; j < cellNodes.length; j += 1) {
        row.cells.push({
          colSpan: tableCellColSpan(cellNodes[j]),
          style: parseTableCellStyle(cellNodes[j]),
          elements: await parseContentElements(cellNodes[j], context)
        });
      }
      rows.push(row);
    }
    return {
      type: "table",
      style: parseTableStyle(node),
      rows: rows
    };
  }

  async function extractParagraphTokens(node, context, paragraph) {
    var tokens = [];
    var rawText = "";
    var cursor = 0;
    var pageBreakAfter = false;

    function pushText(text, style) {
      if (!text) return;
      tokens.push({
        kind: "text",
        text: text,
        style: style || {},
        start: cursor,
        end: cursor + text.length
      });
      rawText += text;
      cursor += text.length;
    }

    function pushBreak(kind) {
      tokens.push({
        kind: kind,
        start: cursor,
        end: cursor + 1
      });
      rawText += "\n";
      cursor += 1;
    }

    async function visit(element, style) {
      var name = localName(element);
      if (name === "r") {
        await visitRun(element, parseRunStyle(element));
        return;
      }
      if (name === "t" || name === "delText") {
        pushText(element.textContent || "", style);
        return;
      }
      if (name === "tab") {
        pushText("\t", style);
        return;
      }
      if (name === "br" || name === "cr") {
        if (wordAttribute(element, "type") === "page") {
          pageBreakAfter = true;
          pushBreak("pageBreak");
        } else {
          pushBreak("break");
        }
        return;
      }
      if (name === "drawing" || name === "pict" || name === "object") {
        await pushImagesFromElement(element);
        return;
      }
      var children = elementChildren(element);
      for (var i = 0; i < children.length; i += 1) {
        if (localName(children[i]) !== "pPr" && localName(children[i]) !== "rPr") {
          await visit(children[i], style);
        }
      }
    }

    async function visitRun(run, style) {
      var children = elementChildren(run);
      for (var i = 0; i < children.length; i += 1) {
        if (localName(children[i]) !== "rPr") {
          await visit(children[i], style);
        }
      }
    }

    async function pushImagesFromElement(element) {
      var ids = extractImageRelationshipIds(element);
      var size = extractDrawingSize(element);
      for (var i = 0; i < ids.length; i += 1) {
        var image = await createParagraphImage(ids[i], size, context, paragraph);
        if (image) {
          paragraph.images.push(image);
          context.images.push(image);
          tokens.push({ kind: "image", image: image });
        }
      }
    }

    var children = elementChildren(node);
    for (var i = 0; i < children.length; i += 1) {
      if (localName(children[i]) !== "pPr") {
        await visit(children[i], {});
      }
    }

    return {
      tokens: tokens,
      rawText: rawText,
      pageBreakAfter: pageBreakAfter
    };
  }

  async function createParagraphImage(relId, size, context, paragraph) {
    var target = context.rels[relId];
    if (!target) return null;
    var asset = await loadMediaAsset(target, context);
    if (!asset) return null;
    return {
      id: "d" + context.docIndex + "-img" + context.images.length,
      docIndex: context.docIndex,
      paragraphId: paragraph.id,
      paragraphIndex: paragraph.index,
      index: context.images.length,
      path: target,
      name: basename(target),
      mime: asset.mime,
      bytes: asset.bytes,
      byteLength: asset.bytes.byteLength,
      url: URL.createObjectURL(asset.blob),
      digest: asset.digest,
      hash: "",
      width: 0,
      height: 0,
      displayWidth: size.width || 0,
      displayHeight: size.height || 0,
      hashError: ""
    };
  }

  async function loadMediaAsset(target, context) {
    if (context.mediaCache[target]) return context.mediaCache[target];
    var entry = context.zip.file(target);
    if (!entry) return null;
    var bytes = await entry.async("uint8array");
    var mime = mimeFromPath(target);
    var blob = new Blob([bytes], { type: mime });
    var asset = {
      bytes: bytes,
      mime: mime,
      blob: blob,
      digest: await digestBytes(bytes)
    };
    context.mediaCache[target] = asset;
    return asset;
  }

  function parsePageSettings(body) {
    var settings = defaultPageSettings();
    var sectPrNodes = getNodesByLocalName(body, "sectPr");
    var sectPr = sectPrNodes.length ? sectPrNodes[sectPrNodes.length - 1] : null;
    if (!sectPr) return settings;

    var pgSz = directChildByLocalName(sectPr, "pgSz");
    if (pgSz) {
      var pageWidth = wordTwipsAttrToPx(pgSz, "w");
      var pageHeight = wordTwipsAttrToPx(pgSz, "h");
      if (pageWidth !== null) settings.widthPx = pageWidth;
      if (pageHeight !== null) settings.heightPx = pageHeight;
    }

    var pgMar = directChildByLocalName(sectPr, "pgMar");
    if (pgMar) {
      var top = wordTwipsAttrToPx(pgMar, "top");
      var right = wordTwipsAttrToPx(pgMar, "right");
      var bottom = wordTwipsAttrToPx(pgMar, "bottom");
      var left = wordTwipsAttrToPx(pgMar, "left");
      if (top !== null) settings.marginTopPx = top;
      if (right !== null) settings.marginRightPx = right;
      if (bottom !== null) settings.marginBottomPx = bottom;
      if (left !== null) settings.marginLeftPx = left;
    }
    return settings;
  }

  function defaultPageSettings() {
    return {
      widthPx: twipsToPx(11906),
      heightPx: twipsToPx(16838),
      marginTopPx: twipsToPx(1440),
      marginRightPx: twipsToPx(1440),
      marginBottomPx: twipsToPx(1440),
      marginLeftPx: twipsToPx(1440)
    };
  }

  function parseParagraphStyle(node) {
    var pPr = directChildByLocalName(node, "pPr");
    var style = {
      textAlign: "",
      marginTopPx: null,
      marginRightPx: null,
      marginBottomPx: null,
      marginLeftPx: null,
      textIndentPx: null,
      lineHeight: "",
      pageBreakBefore: false
    };
    if (!pPr) return style;

    var jc = directChildByLocalName(pPr, "jc");
    if (jc) {
      style.textAlign = wordAlignmentToCss(wordAttribute(jc, "val"));
    }

    var ind = directChildByLocalName(pPr, "ind");
    if (ind) {
      style.marginLeftPx = wordTwipsAttrToPx(ind, "left");
      style.marginRightPx = wordTwipsAttrToPx(ind, "right");
      var firstLine = wordTwipsAttrToPx(ind, "firstLine");
      var hanging = wordTwipsAttrToPx(ind, "hanging");
      if (firstLine !== null) style.textIndentPx = firstLine;
      if (hanging !== null) style.textIndentPx = -hanging;
    }

    var spacing = directChildByLocalName(pPr, "spacing");
    if (spacing) {
      style.marginTopPx = wordTwipsAttrToPx(spacing, "before");
      style.marginBottomPx = wordTwipsAttrToPx(spacing, "after");
      var line = Number(wordAttribute(spacing, "line"));
      if (line) {
        style.lineHeight =
          wordAttribute(spacing, "lineRule") === "auto" || !wordAttribute(spacing, "lineRule")
            ? String(Math.round((line / 240) * 100) / 100)
            : roundedPx(twipsToPx(line));
      }
    }

    var pageBreakBefore = directChildByLocalName(pPr, "pageBreakBefore");
    style.pageBreakBefore = !!pageBreakBefore && wordBoolean(pageBreakBefore);
    return style;
  }

  function parseRunStyle(run) {
    var rPr = directChildByLocalName(run, "rPr");
    var style = {
      bold: false,
      italic: false,
      underline: false,
      color: "",
      backgroundColor: "",
      fontSize: "",
      fontFamily: "",
      verticalAlign: ""
    };
    if (!rPr) return style;

    style.bold = !!directChildByLocalName(rPr, "b") && wordBoolean(directChildByLocalName(rPr, "b"));
    style.italic = !!directChildByLocalName(rPr, "i") && wordBoolean(directChildByLocalName(rPr, "i"));
    style.underline = !!directChildByLocalName(rPr, "u") && wordAttribute(directChildByLocalName(rPr, "u"), "val") !== "none";

    var color = directChildByLocalName(rPr, "color");
    if (color) style.color = wordColorToCss(wordAttribute(color, "val"));

    var highlight = directChildByLocalName(rPr, "highlight");
    if (highlight) style.backgroundColor = wordHighlightToCss(wordAttribute(highlight, "val"));

    var sz = directChildByLocalName(rPr, "sz") || directChildByLocalName(rPr, "szCs");
    var size = sz ? Number(wordAttribute(sz, "val")) : 0;
    if (size) style.fontSize = size / 2 + "pt";

    var fonts = directChildByLocalName(rPr, "rFonts");
    if (fonts) {
      style.fontFamily = cssFontFamily(
        wordAttribute(fonts, "eastAsia") ||
          wordAttribute(fonts, "ascii") ||
          wordAttribute(fonts, "hAnsi")
      );
    }

    var vertAlign = directChildByLocalName(rPr, "vertAlign");
    if (vertAlign) {
      var value = wordAttribute(vertAlign, "val");
      if (value === "superscript") style.verticalAlign = "super";
      if (value === "subscript") style.verticalAlign = "sub";
    }

    return style;
  }

  function parseTableStyle(node) {
    var tblPr = directChildByLocalName(node, "tblPr");
    var style = {
      width: "100%",
      marginLeftPx: null,
      marginRightPx: null
    };
    if (!tblPr) return style;

    var tblW = directChildByLocalName(tblPr, "tblW");
    if (tblW) {
      var width = Number(wordAttribute(tblW, "w"));
      var type = wordAttribute(tblW, "type");
      if (type === "pct" && width) style.width = width / 50 + "%";
      if (type === "dxa" && width) style.width = roundedPx(twipsToPx(width));
    }

    var ind = directChildByLocalName(tblPr, "tblInd");
    if (ind) style.marginLeftPx = wordTwipsAttrToPx(ind, "w");
    return style;
  }

  function parseTableCellStyle(node) {
    var tcPr = directChildByLocalName(node, "tcPr");
    var style = {
      width: "",
      backgroundColor: "",
      verticalAlign: "top",
      paddingTopPx: null,
      paddingRightPx: null,
      paddingBottomPx: null,
      paddingLeftPx: null
    };
    if (!tcPr) return style;

    var tcW = directChildByLocalName(tcPr, "tcW");
    if (tcW && wordAttribute(tcW, "type") === "dxa") {
      style.width = roundedPx(twipsToPx(Number(wordAttribute(tcW, "w")) || 0));
    }

    var shd = directChildByLocalName(tcPr, "shd");
    if (shd) style.backgroundColor = wordColorToCss(wordAttribute(shd, "fill"));

    var vAlign = directChildByLocalName(tcPr, "vAlign");
    if (vAlign) style.verticalAlign = tableVerticalAlignToCss(wordAttribute(vAlign, "val"));

    var tcMar = directChildByLocalName(tcPr, "tcMar");
    if (tcMar) {
      style.paddingTopPx = cellMarginSideToPx(tcMar, "top");
      style.paddingRightPx = cellMarginSideToPx(tcMar, "right");
      style.paddingBottomPx = cellMarginSideToPx(tcMar, "bottom");
      style.paddingLeftPx = cellMarginSideToPx(tcMar, "left");
    }
    return style;
  }

  function tableCellColSpan(node) {
    var tcPr = directChildByLocalName(node, "tcPr");
    var gridSpan = tcPr ? directChildByLocalName(tcPr, "gridSpan") : null;
    return Math.max(1, Number(gridSpan ? wordAttribute(gridSpan, "val") : 1) || 1);
  }

  function splitSentenceRanges(rawText) {
    var result = [];
    var start = 0;
    for (var i = 0; i < rawText.length; i += 1) {
      var ch = rawText[i];
      if (isSentenceBoundary(ch, rawText[i - 1], rawText[i + 1])) {
        pushSentenceRange(result, rawText, start, i + 1);
        start = i + 1;
      }
    }
    pushSentenceRange(result, rawText, start, rawText.length);
    return result;
  }

  function pushSentenceRange(result, rawText, start, end) {
    var value = normalizeDisplayText(rawText.slice(start, end));
    if (!value) return;
    if (value.length > 220) {
      splitLongSentenceRange(rawText, start, end).forEach(function (range) {
        if (range.text) result.push(range);
      });
      return;
    }
    result.push({ start: start, end: end, text: value });
  }

  function splitLongSentenceRange(rawText, start, end) {
    var ranges = [];
    var chunkStart = start;
    for (var i = start; i < end; i += 1) {
      var ch = rawText[i];
      if ((ch === "，" || ch === "," || ch === "、") && i - chunkStart >= 70) {
        ranges.push({
          start: chunkStart,
          end: i + 1,
          text: normalizeDisplayText(rawText.slice(chunkStart, i + 1))
        });
        chunkStart = i + 1;
      }
    }
    var lastText = normalizeDisplayText(rawText.slice(chunkStart, end));
    if (lastText) ranges.push({ start: chunkStart, end: end, text: lastText });
    return ranges;
  }

  function extractDrawingSize(element) {
    var extent = firstNodeByLocalName(element, "extent");
    if (!extent) return { width: 0, height: 0 };
    var cx = Number(extent.getAttribute("cx") || 0);
    var cy = Number(extent.getAttribute("cy") || 0);
    return {
      width: cx ? emuToPx(cx) : 0,
      height: cy ? emuToPx(cy) : 0
    };
  }

  function extractImageRelationshipIds(node) {
    var ids = [];
    var seen = new Set();
    walkElementChildren(node, function (child) {
      var name = localName(child);
      var id = "";
      if (name === "blip") {
        id = getRelationshipAttribute(child, "embed") || getRelationshipAttribute(child, "link");
      } else if (name === "imagedata") {
        id = getRelationshipAttribute(child, "id");
      }
      if (id && !seen.has(id)) {
        seen.add(id);
        ids.push(id);
      }
      return true;
    });
    return ids;
  }

  function getRelationshipAttribute(node, local) {
    return (
      node.getAttribute("r:" + local) ||
      node.getAttribute(local) ||
      node.getAttributeNS("http://schemas.openxmlformats.org/officeDocument/2006/relationships", local)
    );
  }

  function walkElementChildren(node, visitor) {
    Array.prototype.forEach.call(node.childNodes || [], function (child) {
      if (child.nodeType !== 1) return;
      var shouldContinue = visitor(child);
      if (shouldContinue !== false) walkElementChildren(child, visitor);
    });
  }

  function parseXml(text) {
    var xml = new DOMParser().parseFromString(text, "application/xml");
    var parserError = xml.getElementsByTagName("parsererror")[0];
    if (parserError) throw new Error("XML 解析失败");
    return xml;
  }

  function getNodesByLocalName(root, name) {
    return Array.prototype.filter.call(root.getElementsByTagName("*"), function (node) {
      return localName(node) === name;
    });
  }

  function firstNodeByLocalName(root, name) {
    var nodes = getNodesByLocalName(root, name);
    return nodes[0] || null;
  }

  function localName(node) {
    return node.localName || String(node.nodeName || "").split(":").pop();
  }

  function elementChildren(node) {
    return Array.prototype.filter.call(node.childNodes || [], function (child) {
      return child.nodeType === 1;
    });
  }

  function directChildByLocalName(node, name) {
    var children = elementChildren(node);
    for (var i = 0; i < children.length; i += 1) {
      if (localName(children[i]) === name) return children[i];
    }
    return null;
  }

  function directChildrenByLocalName(node, name) {
    return elementChildren(node).filter(function (child) {
      return localName(child) === name;
    });
  }

  function wordAttribute(node, local) {
    if (!node) return "";
    return (
      node.getAttribute("w:" + local) ||
      node.getAttribute(local) ||
      node.getAttributeNS(WORD_NS, local) ||
      ""
    );
  }

  function wordBoolean(node) {
    var value = wordAttribute(node, "val");
    return value !== "0" && value !== "false" && value !== "off";
  }

  function wordTwipsAttrToPx(node, attr) {
    var value = wordAttribute(node, attr);
    if (value === "") return null;
    var number = Number(value);
    return Number.isFinite(number) ? twipsToPx(number) : null;
  }

  function twipsToPx(value) {
    return (value / TWIPS_PER_INCH) * PX_PER_INCH;
  }

  function pxToTwips(value) {
    return (value / PX_PER_INCH) * TWIPS_PER_INCH;
  }

  function emuToPx(value) {
    return (value / EMU_PER_INCH) * PX_PER_INCH;
  }

  function wordAlignmentToCss(value) {
    var map = {
      center: "center",
      right: "right",
      both: "justify",
      distribute: "justify"
    };
    return map[value] || "";
  }

  function tableVerticalAlignToCss(value) {
    var map = {
      center: "middle",
      bottom: "bottom"
    };
    return map[value] || "top";
  }

  function cellMarginSideToPx(tcMar, side) {
    var sideNode = directChildByLocalName(tcMar, side);
    if (!sideNode) return null;
    return wordTwipsAttrToPx(sideNode, "w");
  }

  function wordColorToCss(value) {
    if (!value || value === "auto") return "";
    if (!/^[0-9a-fA-F]{6}$/.test(value) && !/^[0-9a-fA-F]{3}$/.test(value)) return "";
    return "#" + value;
  }

  function wordHighlightToCss(value) {
    var map = {
      yellow: "#fff59d",
      green: "#b7f7c2",
      cyan: "#b7ebff",
      magenta: "#f8b4e9",
      blue: "#bfdbfe",
      red: "#fecaca",
      darkBlue: "#1d4ed8",
      darkCyan: "#0f766e",
      darkGreen: "#166534",
      darkMagenta: "#86198f",
      darkRed: "#991b1b",
      darkYellow: "#854d0e",
      darkGray: "#6b7280",
      lightGray: "#e5e7eb"
    };
    return map[value] || "";
  }

  function cssFontFamily(value) {
    if (!value) return "";
    var clean = String(value).replace(/["'\\;]/g, "").trim();
    return clean ? '"' + clean + '"' : "";
  }

  function normalizeDisplayText(text) {
    return String(text || "")
      .replace(/\u00a0/g, " ")
      .replace(/[ \t\r\n]+/g, " ")
      .trim();
  }

  function isSentenceBoundary(ch, prev, next) {
    if ("。！？!?；;".indexOf(ch) !== -1) return true;
    if (ch === ".") {
      return !(isDigit(prev) && isDigit(next));
    }
    return false;
  }

  function isDigit(ch) {
    return !!ch && /[0-9]/.test(ch);
  }

  function normalizeForCompare(text) {
    return String(text || "")
      .toLowerCase()
      .normalize("NFKC")
      .replace(/[^\p{L}\p{N}]+/gu, "");
  }

  function scheduleAnalyze() {
    clearTimeout(analyzeTimer);
    analyzeTimer = setTimeout(function () {
      analyzeDocuments();
    }, 220);
  }

  async function analyzeDocuments() {
    var docs = getLoadedDocs();
    if (docs.length < 2) {
      updateControls();
      return;
    }
    if (state.isBusy) {
      state.pendingAnalyze = true;
      updateControls();
      return;
    }

    var revision = state.revision;
    state.pendingAnalyze = false;
    state.isBusy = true;
    state.activeMatchId = null;
    state.analysisStats = emptyAnalysisStats();
    renderSummary();
    renderMatches();
    updateControls();

    await waitForFrame();

    try {
      var textResult = await compareText(docs, state.textThreshold, revision);
      if (revision !== state.revision) {
        state.pendingAnalyze = true;
        return;
      }
      state.textMatches = textResult.matches;
      state.imageMatches = [];
      state.analysisStats = mergeAnalysisStats(textResult.stats, null);
      window.__triDifferAnalysisStats = state.analysisStats;
      state.notice = "";
      if (textResult.limited) {
        state.notice = "文本索引已按每组文件对保留前 " + TEXT_MATCH_LIMIT + " 项";
      }
      renderSummary();
      renderDocs();
      renderMatches();
      updateControls();
      await waitForFrame();

      await prepareImageFingerprints(docs);
      var imageResult = await compareImages(docs, state.imageThreshold, revision);
      if (revision !== state.revision) {
        state.pendingAnalyze = true;
        return;
      }
      state.imageMatches = imageResult.matches;
      state.analysisStats = mergeAnalysisStats(textResult.stats, imageResult.stats);
      window.__triDifferAnalysisStats = state.analysisStats;
    } catch (error) {
      showToast(error && error.message ? error.message : "对比失败");
    } finally {
      state.isBusy = false;
      renderAll();
      if (state.notice) showToast(state.notice);
      if (state.pendingAnalyze) {
        scheduleAnalyze();
      }
    }
  }

  async function compareText(docs, threshold, revision) {
    var profilesByDoc = buildTextProfilesByDoc(docs);
    var matches = [];
    var seen = Object.create(null);
    var stats = {
      textCandidates: 0,
      textComparisons: 0,
      textNaivePairs: 0,
      imageCandidates: 0,
      imageComparisons: 0,
      imageNaivePairs: 0
    };

    addExactTextMatches(profilesByDoc.all, threshold, matches, seen, stats);

    for (var i = 0; i < docs.length; i += 1) {
      for (var j = i + 1; j < docs.length; j += 1) {
        if (revision !== state.revision) return { matches: [], stats: stats };
        var left = profilesByDoc.byId[docs[i].index] || [];
        var right = profilesByDoc.byId[docs[j].index] || [];
        stats.textNaivePairs += left.length * right.length;
        compareTextProfilePair(left, right, threshold, matches, seen, stats);
        if ((i * docs.length + j) % COMPARE_YIELD_EVERY === 0) {
          await waitForFrame();
        }
      }
    }
    var limitedResult = limitTextMatchesByPair(matches);
    return {
      matches: limitedResult.matches,
      stats: stats,
      limited: limitedResult.limited
    };
  }

  function limitTextMatchesByPair(matches) {
    var groups = Object.create(null);
    matches.forEach(function (match) {
      var key = docPairKey(match.a.docIndex, match.b.docIndex);
      if (!groups[key]) groups[key] = [];
      groups[key].push(match);
    });

    var limited = [];
    var wasLimited = false;
    Object.keys(groups).forEach(function (key) {
      var group = groups[key].slice().sort(compareTextMatches);
      if (group.length > TEXT_MATCH_LIMIT) wasLimited = true;
      limited = limited.concat(group.slice(0, TEXT_MATCH_LIMIT));
    });
    limited.sort(compareTextMatches);
    return { matches: limited, limited: wasLimited };
  }

  function compareTextMatches(a, b) {
    return b.score - a.score || a.a.docIndex - b.a.docIndex || a.a.paragraphIndex - b.a.paragraphIndex;
  }

  function docPairKey(leftIndex, rightIndex) {
    var a = Math.min(leftIndex, rightIndex);
    var b = Math.max(leftIndex, rightIndex);
    return a + "|" + b;
  }

  function comparableSentences(doc) {
    return doc.sentences.filter(function (sentence) {
      return sentence.normalized.length >= MIN_TEXT_LENGTH;
    });
  }

  function buildTextProfilesByDoc(docs) {
    var byId = Object.create(null);
    var all = [];
    docs.forEach(function (doc) {
      var profiles = comparableSentences(doc).map(function (sentence) {
        return createTextProfile(sentence);
      });
      byId[doc.index] = profiles;
      all = all.concat(profiles);
    });
    return { byId: byId, all: all };
  }

  function createTextProfile(sentence) {
    var normalized = sentence.normalized;
    var map = bigramMap(normalized);
    return {
      sentence: sentence,
      normalized: normalized,
      length: normalized.length,
      bigramMap: map,
      bigramKeys: Object.keys(map),
      bigramCount: Math.max(normalized.length - 1, 1),
      uid: sentence.id,
      docIndex: sentence.docIndex
    };
  }

  function addExactTextMatches(profiles, threshold, matches, seen, stats) {
    var groups = Object.create(null);
    profiles.forEach(function (profile) {
      var key = profile.normalized;
      if (!groups[key]) groups[key] = [];
      groups[key].push(profile);
    });
    Object.keys(groups).forEach(function (key) {
      var group = groups[key];
      if (group.length < 2) return;
      for (var i = 0; i < group.length; i += 1) {
        for (var j = i + 1; j < group.length; j += 1) {
          if (group[i].docIndex === group[j].docIndex) continue;
          stats.textCandidates += 1;
          stats.textComparisons += 1;
          addTextMatch(group[i], group[j], 1, threshold, matches, seen, stats);
        }
      }
    });
  }

  function compareTextProfilePair(left, right, threshold, matches, seen, stats) {
    if (!left.length || !right.length) return;
    var indexed = buildTextCandidateIndex(right);
    left.forEach(function (leftProfile) {
      var candidates = collectTextCandidates(leftProfile, indexed);
      Object.keys(candidates).forEach(function (uid) {
        var rightProfile = candidates[uid];
        if (!rightProfile || !lengthsCanMatch(leftProfile.normalized, rightProfile.normalized)) return;
        if (seen[textProfilePairKey(leftProfile, rightProfile)]) return;
        stats.textCandidates += 1;
        stats.textComparisons += 1;
        var score = textSimilarityProfiles(leftProfile, rightProfile);
        addTextMatch(leftProfile, rightProfile, score, threshold, matches, seen, stats);
      });
    });
  }

  function buildTextCandidateIndex(profiles) {
    var index = Object.create(null);
    profiles.forEach(function (profile) {
      var bucket = textLengthBucket(profile.length);
      profile.bigramKeys.forEach(function (gram) {
        var key = bucket + "|" + gram;
        if (!index[key]) index[key] = [];
        index[key].push(profile);
      });
    });
    return index;
  }

  function collectTextCandidates(profile, index) {
    var result = Object.create(null);
    var buckets = candidateLengthBuckets(profile.length);
    profile.bigramKeys.forEach(function (gram) {
      buckets.forEach(function (bucket) {
        var profiles = index[bucket + "|" + gram];
        if (!profiles) return;
        profiles.forEach(function (candidate) {
          result[candidate.uid] = candidate;
        });
      });
    });
    return result;
  }

  function candidateLengthBuckets(length) {
    var min = Math.max(MIN_TEXT_LENGTH, Math.floor(length * 0.36));
    var max = Math.ceil(length / 0.36);
    var start = textLengthBucket(min);
    var end = textLengthBucket(max);
    var buckets = [];
    for (var bucket = start; bucket <= end; bucket += 1) {
      buckets.push(bucket);
    }
    return buckets;
  }

  function textLengthBucket(length) {
    return Math.floor(length / TEXT_LENGTH_BUCKET_SIZE);
  }

  function addTextMatch(left, right, score, threshold, matches, seen, stats) {
    if (score < threshold) return;
    var a = left.docIndex <= right.docIndex ? left : right;
    var b = left.docIndex <= right.docIndex ? right : left;
    var key = textProfilePairKey(a, b);
    if (seen[key]) return;
    seen[key] = true;
    matches.push({
      id: "t-" + a.sentence.id + "-" + b.sentence.id,
      type: "text",
      score: score,
      a: a.sentence,
      b: b.sentence
    });
  }

  function textProfilePairKey(left, right) {
    var a = left.docIndex <= right.docIndex ? left : right;
    var b = left.docIndex <= right.docIndex ? right : left;
    return a.uid + "|" + b.uid;
  }

  function lengthsCanMatch(left, right) {
    if (!left || !right) return false;
    var min = Math.min(left.length, right.length);
    var max = Math.max(left.length, right.length);
    return min / max >= 0.36 || max - min <= 8;
  }

  function textSimilarity(left, right) {
    if (!left || !right) return 0;
    if (left === right) return 1;
    var shorter = left.length < right.length ? left : right;
    var longer = left.length < right.length ? right : left;
    var lengthRatio = shorter.length / longer.length;
    var containment = longer.indexOf(shorter) !== -1 ? 0.86 + 0.14 * lengthRatio : 0;
    var dice = diceCoefficient(left, right);
    return Math.max(containment, dice);
  }

  function textSimilarityProfiles(left, right) {
    if (!left.normalized || !right.normalized) return 0;
    if (left.normalized === right.normalized) return 1;
    var shorter = left.length < right.length ? left : right;
    var longer = left.length < right.length ? right : left;
    var lengthRatio = shorter.length / longer.length;
    var containment = longer.normalized.indexOf(shorter.normalized) !== -1 ? 0.86 + 0.14 * lengthRatio : 0;
    var dice = diceCoefficientProfiles(left, right);
    return Math.max(containment, dice);
  }

  function diceCoefficientProfiles(left, right) {
    if (left.length < 2 || right.length < 2) return left.normalized === right.normalized ? 1 : 0;
    var small = left.bigramKeys.length < right.bigramKeys.length ? left : right;
    var large = small === left ? right : left;
    var intersection = 0;
    small.bigramKeys.forEach(function (key) {
      if (large.bigramMap[key]) intersection += Math.min(small.bigramMap[key], large.bigramMap[key]);
    });
    return (2 * intersection) / (left.bigramCount + right.bigramCount);
  }

  function diceCoefficient(left, right) {
    if (left.length < 2 || right.length < 2) return left === right ? 1 : 0;
    var leftMap = bigramMap(left);
    var rightMap = bigramMap(right);
    var intersection = 0;
    Object.keys(leftMap).forEach(function (key) {
      if (rightMap[key]) intersection += Math.min(leftMap[key], rightMap[key]);
    });
    return (2 * intersection) / (Math.max(left.length - 1, 1) + Math.max(right.length - 1, 1));
  }

  function bigramMap(value) {
    var map = Object.create(null);
    for (var i = 0; i < value.length - 1; i += 1) {
      var key = value.slice(i, i + 2);
      map[key] = (map[key] || 0) + 1;
    }
    return map;
  }

  async function prepareImageFingerprints(docs) {
    var allImages = [];
    docs.forEach(function (doc) {
      allImages = allImages.concat(doc.images);
    });
    for (var i = 0; i < allImages.length; i += 1) {
      var image = allImages[i];
      if (image.hash || image.hashError) continue;
      try {
        var fingerprint = await fingerprintImage(image.url);
        image.hash = fingerprint.hash;
        image.width = fingerprint.width;
        image.height = fingerprint.height;
      } catch (error) {
        image.hashError = error && error.message ? error.message : "图片指纹失败";
      }
      if (i % COMPARE_YIELD_EVERY === 0) {
        await waitForFrame();
      }
    }
  }

  async function compareImages(docs, threshold, revision) {
    var profiles = buildImageProfiles(docs);
    var matches = [];
    var candidates = Object.create(null);
    var stats = {
      textCandidates: 0,
      textComparisons: 0,
      textNaivePairs: 0,
      imageCandidates: 0,
      imageComparisons: 0,
      imageNaivePairs: imageNaivePairCount(docs)
    };

    collectExactImageCandidates(profiles, candidates);
    collectHashBandImageCandidates(profiles, threshold, candidates);

    var keys = Object.keys(candidates);
    for (var i = 0; i < keys.length; i += 1) {
      if (revision !== state.revision) return { matches: [], stats: stats };
      var pair = candidates[keys[i]];
      stats.imageCandidates += 1;
      stats.imageComparisons += 1;
      var left = pair.left.image;
      var right = pair.right.image;
      var exact = left.digest && left.digest === right.digest;
      var distance = exact ? 0 : 65;
      var score = exact ? 1 : 0;
      if (!exact && left.hash && right.hash) {
        distance = hammingDistance(left.hash, right.hash);
        score = Math.max(0, 1 - distance / left.hash.length);
      }
      if (exact || distance <= threshold) {
        matches.push({
          id: "i-" + left.id + "-" + right.id,
          type: "image",
          exact: exact,
          score: score,
          distance: distance,
          a: left,
          b: right
        });
      }
      if (i % COMPARE_YIELD_EVERY === 0) {
        await waitForFrame();
      }
    }
    matches.sort(function (a, b) {
      return b.score - a.score || a.distance - b.distance;
    });
    return { matches: matches, stats: stats };
  }

  function buildImageProfiles(docs) {
    var profiles = [];
    docs.forEach(function (doc) {
      doc.images.forEach(function (image) {
        profiles.push({
          image: image,
          uid: image.id,
          docIndex: image.docIndex
        });
      });
    });
    return profiles;
  }

  function imageNaivePairCount(docs) {
    var count = 0;
    for (var i = 0; i < docs.length; i += 1) {
      for (var j = i + 1; j < docs.length; j += 1) {
        count += docs[i].images.length * docs[j].images.length;
      }
    }
    return count;
  }

  function collectExactImageCandidates(profiles, candidates) {
    var groups = Object.create(null);
    profiles.forEach(function (profile) {
      var digest = profile.image.digest;
      if (!digest) return;
      if (!groups[digest]) groups[digest] = [];
      groups[digest].push(profile);
    });
    Object.keys(groups).forEach(function (digest) {
      addProfileGroupPairs(groups[digest], candidates);
    });
  }

  function collectHashBandImageCandidates(profiles, threshold, candidates) {
    var groups = Object.create(null);
    profiles.forEach(function (profile) {
      if (!profile.image.hash) return;
      imageHashBandKeys(profile.image.hash, threshold).forEach(function (key) {
        if (!groups[key]) groups[key] = [];
        groups[key].push(profile);
      });
    });
    Object.keys(groups).forEach(function (key) {
      addProfileGroupPairs(groups[key], candidates);
    });
  }

  function addProfileGroupPairs(group, candidates) {
    if (group.length < 2) return;
    for (var i = 0; i < group.length; i += 1) {
      for (var j = i + 1; j < group.length; j += 1) {
        if (group[i].docIndex === group[j].docIndex) continue;
        var left = group[i].docIndex <= group[j].docIndex ? group[i] : group[j];
        var right = group[i].docIndex <= group[j].docIndex ? group[j] : group[i];
        candidates[left.uid + "|" + right.uid] = { left: left, right: right };
      }
    }
  }

  function imageHashBandKeys(hash, threshold) {
    var bandCount = Math.max(1, Math.min(hash.length, Math.floor(threshold) + 1));
    var keys = [];
    for (var i = 0; i < bandCount; i += 1) {
      var start = Math.floor((i * hash.length) / bandCount);
      var end = Math.floor(((i + 1) * hash.length) / bandCount);
      keys.push(i + ":" + hash.slice(start, end));
    }
    return keys;
  }

  async function fingerprintImage(url) {
    var image = await loadImage(url);
    var canvas = document.createElement("canvas");
    canvas.width = 9;
    canvas.height = 8;
    var ctx = canvas.getContext("2d", { willReadFrequently: true });
    if (!ctx) throw new Error("Canvas 不可用");
    ctx.drawImage(image, 0, 0, 9, 8);
    var data = ctx.getImageData(0, 0, 9, 8).data;
    var gray = [];
    for (var i = 0; i < data.length; i += 4) {
      gray.push(data[i] * 0.299 + data[i + 1] * 0.587 + data[i + 2] * 0.114);
    }
    var bits = "";
    for (var y = 0; y < 8; y += 1) {
      for (var x = 0; x < 8; x += 1) {
        bits += gray[y * 9 + x] > gray[y * 9 + x + 1] ? "1" : "0";
      }
    }
    return {
      hash: bits,
      width: image.naturalWidth || image.width,
      height: image.naturalHeight || image.height
    };
  }

  function loadImage(url) {
    return new Promise(function (resolve, reject) {
      var image = new Image();
      image.onload = function () {
        resolve(image);
      };
      image.onerror = function () {
        reject(new Error("图片无法加载"));
      };
      image.src = url;
    });
  }

  function hammingDistance(left, right) {
    var distance = Math.abs(left.length - right.length);
    var limit = Math.min(left.length, right.length);
    for (var i = 0; i < limit; i += 1) {
      if (left[i] !== right[i]) distance += 1;
    }
    return distance;
  }

  async function digestBytes(bytes) {
    if (window.crypto && window.crypto.subtle) {
      try {
        var digest = await window.crypto.subtle.digest("SHA-256", bytes);
        return Array.from(new Uint8Array(digest))
          .map(function (value) {
            return value.toString(16).padStart(2, "0");
          })
          .join("");
      } catch (error) {
        return fallbackDigest(bytes);
      }
    }
    return fallbackDigest(bytes);
  }

  function fallbackDigest(bytes) {
    var hash = 2166136261;
    for (var i = 0; i < bytes.length; i += 1) {
      hash ^= bytes[i];
      hash = Math.imul(hash, 16777619);
    }
    return "fnv-" + (hash >>> 0).toString(16);
  }

  function emptyAnalysisStats() {
    return {
      textCandidates: 0,
      textComparisons: 0,
      textNaivePairs: 0,
      imageCandidates: 0,
      imageComparisons: 0,
      imageNaivePairs: 0
    };
  }

  function mergeAnalysisStats(textStats, imageStats) {
    var stats = emptyAnalysisStats();
    Object.keys(stats).forEach(function (key) {
      stats[key] = (textStats && textStats[key] ? textStats[key] : 0) + (imageStats && imageStats[key] ? imageStats[key] : 0);
    });
    return stats;
  }

  function buildMarkerSets() {
    var sets = {
      sentences: new Set(),
      images: new Set(),
      activeSentences: new Set(),
      activeImages: new Set()
    };
    var scope = currentMatchScope();
    state.textMatches.forEach(function (match) {
      if (!matchInScope(match, scope)) return;
      sets.sentences.add(match.a.id);
      sets.sentences.add(match.b.id);
      if (match.id === state.activeMatchId) {
        sets.activeSentences.add(match.a.id);
        sets.activeSentences.add(match.b.id);
      }
    });
    state.imageMatches.forEach(function (match) {
      if (!matchInScope(match, scope)) return;
      sets.images.add(match.a.id);
      sets.images.add(match.b.id);
      if (match.id === state.activeMatchId) {
        sets.activeImages.add(match.a.id);
        sets.activeImages.add(match.b.id);
      }
    });
    return sets;
  }

  function activateMatch(matchId) {
    state.activeMatchId = matchId;
    var match = findMatch(matchId);
    renderDocs();
    renderFileSlots();
    renderSummary();
    renderMatches();
    if (!match) return;
    var ids =
      match.type === "text"
        ? [sentenceDomId(match.a.id), sentenceDomId(match.b.id)]
        : [imageDomId(match.a.id), imageDomId(match.b.id)];
    requestAnimationFrame(function () {
      ids.forEach(function (id) {
        var el = document.getElementById(id);
        if (el) scrollInsidePane(el);
      });
    });
  }

  function scrollInsidePane(element) {
    var pane = element.closest(".doc-body");
    if (!pane) {
      element.scrollIntoView({ block: "center", behavior: "smooth" });
      return;
    }
    var elementRect = element.getBoundingClientRect();
    var paneRect = pane.getBoundingClientRect();
    var top =
      pane.scrollTop + elementRect.top - paneRect.top - pane.clientHeight / 2 + elementRect.height / 2;
    pane.scrollTo({ top: Math.max(0, top), behavior: "smooth" });
  }

  function findMatch(id) {
    return state.textMatches.concat(state.imageMatches).find(function (match) {
      return match.id === id;
    });
  }

  function getVisibleMatches() {
    var all = [];
    var scope = currentMatchScope();
    if (state.activeFilter === "all" || state.activeFilter === "text") {
      all = all.concat(state.textMatches);
    }
    if (state.activeFilter === "all" || state.activeFilter === "image") {
      all = all.concat(state.imageMatches);
    }
    all = all.filter(function (match) {
      return matchInScope(match, scope);
    });
    all.sort(function (a, b) {
      return b.score - a.score;
    });
    return all;
  }

  function getCurrentMatches() {
    var scope = currentMatchScope();
    return state.textMatches.concat(state.imageMatches).filter(function (match) {
      return matchInScope(match, scope);
    });
  }

  function currentMatchScope() {
    var docIds = currentVisibleDocs().map(function (doc) {
      return doc.index;
    });
    var docSet = Object.create(null);
    docIds.forEach(function (id) {
      docSet[id] = true;
    });
    return { docIds: docIds, docSet: docSet };
  }

  function currentVisibleDocs() {
    return compareWindows()
      .map(function (win) {
        return getDocById(win.docId);
      })
      .filter(function (doc) {
        return doc && !doc.error && !doc.isLoading;
      });
  }

  function matchInScope(match, scope) {
    if (!match || !scope || scope.docIds.length < 2) return false;
    return !!scope.docSet[match.a.docIndex] && !!scope.docSet[match.b.docIndex];
  }

  function exportIndex() {
    var payload = {
      generatedAt: new Date().toISOString(),
      thresholds: {
        text: state.textThreshold,
        imageDistance: state.imageThreshold
      },
      documents: getLoadedDocs().map(function (doc) {
        return {
          index: docLabel(doc.index),
          name: doc.name,
          paragraphs: doc.paragraphs.length,
          sentences: doc.sentences.length,
          images: doc.images.length
        };
      }),
      textMatches: state.textMatches.map(function (match) {
        return {
          score: Number(match.score.toFixed(4)),
          a: exportTextSide(match.a),
          b: exportTextSide(match.b)
        };
      }),
      imageMatches: state.imageMatches.map(function (match) {
        return {
          exact: match.exact,
          score: Number(match.score.toFixed(4)),
          distance: match.distance,
          a: exportImageSide(match.a),
          b: exportImageSide(match.b)
        };
      })
    };
    var blob = new Blob([JSON.stringify(payload, null, 2)], { type: "application/json" });
    var url = URL.createObjectURL(blob);
    var link = document.createElement("a");
    link.href = url;
    link.download = "word-compare-index.json";
    link.click();
    URL.revokeObjectURL(url);
  }

  function exportTextSide(sentence) {
    return {
      document: docLabel(sentence.docIndex),
      paragraph: sentence.paragraphIndex + 1,
      sentence: sentence.index + 1,
      text: sentence.text
    };
  }

  function exportImageSide(image) {
    return {
      document: docLabel(image.docIndex),
      paragraph: image.paragraphIndex + 1,
      image: image.index + 1,
      name: image.name,
      size: image.byteLength,
      dimensions: image.width && image.height ? image.width + "x" + image.height : ""
    };
  }

  function getLoadedDocs() {
    return state.docs.filter(function (doc) {
      return doc && !doc.error && !doc.isLoading;
    });
  }

  function getDocById(id) {
    if (id === null || id === undefined) return null;
    return (
      state.docs.find(function (doc) {
        return doc.index === id;
      }) || null
    );
  }

  function replaceDoc(id, nextDoc) {
    var index = state.docs.findIndex(function (doc) {
      return doc.index === id;
    });
    if (index !== -1) state.docs[index] = nextDoc;
  }

  function removeDoc(id) {
    var doc = getDocById(id);
    if (doc) revokeDocUrls(doc);
    state.docs = state.docs.filter(function (item) {
      return item.index !== id;
    });
    state.tasks.forEach(function (task) {
      task.windows.forEach(function (win) {
        if (win.docId === id) win.docId = null;
      });
    });
    normalizeViewWindows();
    clearMatches();
    bumpRevision();
    renderAll();
    if (getLoadedDocs().length >= 2) scheduleAnalyze();
  }

  function clearMatches() {
    state.textMatches = [];
    state.imageMatches = [];
    state.analysisStats = emptyAnalysisStats();
    state.activeMatchId = null;
  }

  function expandedLoadedWindows() {
    return compareWindows()
      .map(function (win) {
        return getDocById(win.docId);
      })
      .filter(function (doc) {
        return doc && !doc.error && !doc.isLoading;
      });
  }

  function expandedWindows() {
    return compareWindows();
  }

  function compareWindows() {
    normalizeViewWindows();
    return state.viewWindows.slice(0, INITIAL_VIEW_WINDOWS);
  }

  function resetTasks() {
    var windows = [
      { id: 0, docId: null },
      { id: 1, docId: null }
    ];
    state.tasks = [{ id: 0, name: "任务 1", windows: windows, activeWindowId: 0 }];
    state.activeTaskId = 0;
    state.viewWindows = windows;
    state.activeWindowId = 0;
    state.nextTaskId = 1;
    state.nextWindowId = 2;
  }

  function getActiveTask() {
    var task =
      state.tasks.find(function (item) {
        return item.id === state.activeTaskId;
      }) || state.tasks[0];
    if (task) state.activeTaskId = task.id;
    return task || null;
  }

  function activateTask(taskId) {
    var task = state.tasks.find(function (item) {
      return item.id === taskId;
    });
    if (!task) return;
    state.activeTaskId = task.id;
    state.viewWindows = task.windows;
    state.activeWindowId = task.activeWindowId;
    state.activeMatchId = null;
    normalizeViewWindows();
    renderAll();
  }

  function addTask() {
    if (state.tasks.length >= MAX_TASKS) {
      showToast("最多保留 " + MAX_TASKS + " 个任务");
      return;
    }
    var task = createTask();
    state.tasks.push(task);
    activateTask(task.id);
  }

  function createTask() {
    var taskId = state.nextTaskId;
    var windows = [];
    state.nextTaskId += 1;
    for (var i = 0; i < INITIAL_VIEW_WINDOWS; i += 1) {
      windows.push({ id: state.nextWindowId, docId: null });
      state.nextWindowId += 1;
    }
    return {
      id: taskId,
      name: "任务 " + (taskId + 1),
      windows: windows,
      activeWindowId: windows[0].id
    };
  }

  function removeTask(taskId) {
    if (state.tasks.length <= 1) return;
    var index = state.tasks.findIndex(function (task) {
      return task.id === taskId;
    });
    if (index === -1) return;
    var wasActive = state.tasks[index].id === state.activeTaskId;
    state.tasks.splice(index, 1);
    if (wasActive) {
      var nextTask = state.tasks[Math.max(0, index - 1)] || state.tasks[0];
      state.activeTaskId = nextTask.id;
      state.viewWindows = nextTask.windows;
      state.activeWindowId = nextTask.activeWindowId;
    }
    normalizeViewWindows();
    renderAll();
  }

  function ensureVisibleDoc(id) {
    if (windowIndexByDoc(id) !== -1) return;
    for (var i = 0; i < state.viewWindows.length; i += 1) {
      if (!getDocById(state.viewWindows[i].docId)) {
        state.viewWindows[i].docId = id;
        return;
      }
    }
  }

  function normalizeViewWindows() {
    var task = getActiveTask();
    if (!task) return;
    state.viewWindows = (task.windows || []).slice(0, INITIAL_VIEW_WINDOWS);
    task.windows = state.viewWindows;
    while (state.viewWindows.length < INITIAL_VIEW_WINDOWS) {
      addWindowObject(null);
    }
    state.viewWindows.forEach(function (win) {
      if (!getDocById(win.docId)) win.docId = null;
    });
    if (!getWindowById(state.activeWindowId)) {
      state.activeWindowId = state.viewWindows[0] ? state.viewWindows[0].id : null;
    }
    task.activeWindowId = state.activeWindowId;
  }

  function windowIndexByDoc(id) {
    return state.viewWindows.findIndex(function (win) {
      return win.docId === id;
    });
  }

  function getWindowById(id) {
    return (
      state.viewWindows.find(function (win) {
        return win.id === id;
      }) || null
    );
  }

  function setWindowDoc(windowId, docId) {
    var win = getWindowById(windowId);
    if (!win) return;
    selectActiveWindow(win.id, false);
    if (docId === null || docId === undefined) {
      win.docId = null;
      state.activeMatchId = null;
      renderAll();
      return;
    }
    if (!getDocById(docId)) return;
    var oldDocId = win.docId;
    var otherIndex = windowIndexByDoc(docId);
    if (otherIndex !== -1 && state.viewWindows[otherIndex].id !== windowId) {
      state.viewWindows[otherIndex].docId = oldDocId || null;
    }
    win.docId = docId;
    state.activeMatchId = null;
    renderAll();
  }

  function selectActiveWindow(windowId, refreshSidebar) {
    var win = getWindowById(windowId);
    if (!win) return;
    state.activeWindowId = win.id;
    var task = getActiveTask();
    if (task) task.activeWindowId = win.id;
    if (refreshSidebar) renderFileSlots();
    updateActiveWindowStyles();
  }

  function openDocInActiveWindow(docId) {
    var win = getWindowById(state.activeWindowId) || state.viewWindows[0];
    if (!win) return;
    setWindowDoc(win.id, docId);
  }

  function addWindowObject(docId) {
    state.viewWindows.push({
      id: state.nextWindowId,
      docId: docId
    });
    state.nextWindowId += 1;
  }

  function docLabel(id) {
    var index = state.docs.findIndex(function (doc) {
      return doc.index === id;
    });
    return "文件 " + (index === -1 ? id + 1 : index + 1);
  }

  function windowLabel(paneIndex) {
    return "窗口 " + windowLetter(paneIndex);
  }

  function windowLetter(paneIndex) {
    return paneIndex === 0 ? "A" : paneIndex === 1 ? "B" : String(paneIndex + 1);
  }

  function bumpRevision() {
    state.revision += 1;
  }

  function formatDocStats(doc) {
    if (doc.isLoading) return "读取中";
    return doc.paragraphs.length + " 段 / " + doc.sentences.length + " 句 / " + doc.images.length + " 图";
  }

  function routeLabel(leftIndex, rightIndex) {
    return docLabel(leftIndex) + " ↔ " + docLabel(rightIndex);
  }

  function paragraphDomId(id) {
    return "para-" + id;
  }

  function sentenceDomId(id) {
    return "sent-" + id;
  }

  function imageDomId(id) {
    return "img-" + id;
  }

  function normalizeZipPath(base, target) {
    if (/^[a-z]+:/i.test(target)) return target;
    var stack = base ? base.split("/") : [];
    target.split("/").forEach(function (part) {
      if (!part || part === ".") return;
      if (part === "..") {
        stack.pop();
      } else {
        stack.push(part);
      }
    });
    return stack.join("/");
  }

  function basename(path) {
    return String(path || "").split("/").pop() || "image";
  }

  function mimeFromPath(path) {
    var ext = basename(path).split(".").pop().toLowerCase();
    var map = {
      png: "image/png",
      jpg: "image/jpeg",
      jpeg: "image/jpeg",
      gif: "image/gif",
      bmp: "image/bmp",
      webp: "image/webp",
      svg: "image/svg+xml",
      tif: "image/tiff",
      tiff: "image/tiff"
    };
    return map[ext] || "application/octet-stream";
  }

  function waitForFrame() {
    return new Promise(function (resolve) {
      requestAnimationFrame(function () {
        requestAnimationFrame(resolve);
      });
    });
  }

  function revokeDocUrls(doc) {
    (doc.images || []).forEach(function (image) {
      if (image.url) URL.revokeObjectURL(image.url);
    });
  }

  function showToast(message) {
    els.toast.textContent = message;
    els.toast.classList.add("is-visible");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () {
      els.toast.classList.remove("is-visible");
    }, 2600);
  }

  function escapeHtml(value) {
    return String(value || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }
})();
