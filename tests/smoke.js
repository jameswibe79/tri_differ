const path = require("path");
const { pathToFileURL } = require("url");

async function loadPlaywright() {
  try {
    return require("playwright");
  } catch (error) {
    return require("/Users/cdy/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/playwright");
  }
}

async function main() {
  const playwright = await loadPlaywright();
  const root = path.resolve(__dirname, "..");
  const files = [
    "/tmp/tri_differ_smoke/doc1.docx",
    "/tmp/tri_differ_smoke/doc2.docx",
    "/tmp/tri_differ_smoke/doc3.docx",
    "/tmp/tri_differ_smoke/doc4.docx",
  ];
  const browser = await playwright.chromium.launch({ headless: true, channel: "chrome" });
  const page = await browser.newPage({ viewport: { width: 1440, height: 980 } });
  const errors = [];

  page.on("pageerror", (error) => errors.push(error.message));
  page.on("console", (message) => {
    if (message.type() === "error") errors.push(message.text());
  });

  await page.goto(pathToFileURL(path.join(root, "index.html")).href, { waitUntil: "load" });

  await page.setInputFiles("input[data-add-docs]", files);
  await page.waitForFunction(() => document.querySelectorAll(".file-node.is-loaded").length === 4, null, {
    timeout: 15000,
  });
  await page.waitForFunction(
    () =>
      Array.from(document.querySelectorAll("[data-file-doc] .file-node-name")).some((el) =>
        el.textContent.includes("doc4.docx"),
      ),
    null,
    { timeout: 10000 },
  );

  await page.waitForFunction(() => document.querySelectorAll(".doc-pane").length === 2, null, {
    timeout: 5000,
  });
  await page.waitForFunction(
    () =>
      Array.from(document.querySelectorAll(".doc-title")).some((el) => el.textContent.includes("doc1.docx")) &&
      Array.from(document.querySelectorAll(".doc-title")).some((el) => el.textContent.includes("doc2.docx")),
    null,
    { timeout: 5000 },
  );

  await page.click('[data-window-row="1"] [data-select-window]');
  await page.waitForFunction(() => document.querySelector('[data-window-row="1"]').classList.contains("is-selected"), null, {
    timeout: 5000,
  });
  await page.dblclick('[data-file-doc="2"]');
  await page.waitForFunction(
    () =>
      Array.from(document.querySelectorAll(".doc-title")).some((el) => el.textContent.includes("doc3.docx")) &&
      !Array.from(document.querySelectorAll(".doc-title")).some((el) => el.textContent.includes("doc2.docx")),
    null,
    { timeout: 5000 },
  );
  const taskOneTitles = await page.evaluate(() =>
    Array.from(document.querySelectorAll(".doc-title")).map((el) => el.textContent.trim()),
  );

  await page.click("[data-add-task]");
  await page.waitForFunction(
    () =>
      document.querySelectorAll(".task-row").length === 2 &&
      Array.from(document.querySelectorAll(".doc-title")).every((el) => el.textContent.includes("窗口")),
    null,
    { timeout: 5000 },
  );
  await page.dblclick('[data-file-doc="3"]');
  await page.waitForFunction(
    () => Array.from(document.querySelectorAll(".doc-title")).some((el) => el.textContent.includes("doc4.docx")),
    null,
    { timeout: 5000 },
  );
  const taskTwoTitles = await page.evaluate(() =>
    Array.from(document.querySelectorAll(".doc-title")).map((el) => el.textContent.trim()),
  );

  await page.click('[data-activate-task="0"]');
  await page.waitForFunction(
    () =>
      Array.from(document.querySelectorAll(".doc-title")).some((el) => el.textContent.includes("doc1.docx")) &&
      Array.from(document.querySelectorAll(".doc-title")).some((el) => el.textContent.includes("doc3.docx")),
    null,
    { timeout: 5000 },
  );
  const taskOneRestoredTitles = await page.evaluate(() =>
    Array.from(document.querySelectorAll(".doc-title")).map((el) => el.textContent.trim()),
  );

  const widthBeforeCollapse = await page.locator(".docs-grid").evaluate((el) => el.getBoundingClientRect().width);
  await page.click("#toggleLeftRail");
  await page.waitForFunction(() => document.querySelector(".workspace").classList.contains("is-left-collapsed"), null, {
    timeout: 5000,
  });
  await page.waitForFunction(
    (widthBefore) => document.querySelector(".docs-grid").getBoundingClientRect().width > widthBefore + 240,
    widthBeforeCollapse,
    { timeout: 5000 },
  );
  const widthAfterCollapse = await page.locator(".docs-grid").evaluate((el) => el.getBoundingClientRect().width);
  await page.click("#toggleLeftRail");
  await page.waitForFunction(() => !document.querySelector(".workspace").classList.contains("is-left-collapsed"), null, {
    timeout: 5000,
  });
  await page.waitForFunction(
    (widthBefore) => Math.abs(document.querySelector(".docs-grid").getBoundingClientRect().width - widthBefore) < 30,
    widthBeforeCollapse,
    { timeout: 5000 },
  );
  const rightWidthBeforeCollapse = await page.locator(".docs-grid").evaluate((el) => el.getBoundingClientRect().width);
  await page.click("#toggleRightRail");
  await page.waitForFunction(() => document.querySelector(".workspace").classList.contains("is-right-collapsed"), null, {
    timeout: 5000,
  });
  await page.waitForFunction(
    (widthBefore) => document.querySelector(".docs-grid").getBoundingClientRect().width > widthBefore + 300,
    rightWidthBeforeCollapse,
    { timeout: 5000 },
  );
  const widthAfterRightCollapse = await page.locator(".docs-grid").evaluate((el) => el.getBoundingClientRect().width);
  await page.click("#toggleRightRail");
  await page.waitForFunction(() => !document.querySelector(".workspace").classList.contains("is-right-collapsed"), null, {
    timeout: 5000,
  });

  await page.waitForFunction(() => Number.parseFloat(getComputedStyle(document.querySelector(".word-pages")).zoom) < 1, null, {
    timeout: 5000,
  });
  await page.locator("#pageZoom").evaluate((el) => {
    el.value = "1";
    el.dispatchEvent(new Event("input", { bubbles: true }));
  });
  await page.waitForFunction(() => document.querySelector("#zoomValue").textContent.trim() === "100%", null, {
    timeout: 5000,
  });
  await page.click("#fitZoom");
  await page.waitForFunction(() => document.querySelector("#zoomValue").textContent.trim() === "适合页", null, {
    timeout: 5000,
  });
  await page.waitForFunction(() => Number.parseFloat(getComputedStyle(document.querySelector(".word-pages")).zoom) < 1, null, {
    timeout: 5000,
  });
  await page.waitForFunction(
    () =>
      document.querySelector(".summary-section").classList.contains("is-collapsed") &&
      document.querySelectorAll(".summary-compact .compact-stat").length === 3,
    null,
    { timeout: 5000 },
  );
  const collapsedOverview = await page.evaluate(() => ({
    height: Math.round(document.querySelector(".summary-section").getBoundingClientRect().height),
    compactStats: document.querySelectorAll(".summary-compact .compact-stat").length,
    gridHidden: getComputedStyle(document.querySelector(".summary-grid")).display === "none",
  }));
  await page.click("#toggleSummary");
  await page.waitForFunction(() => document.querySelector(".summary-section").classList.contains("is-expanded"), null, {
    timeout: 5000,
  });
  const expandedOverview = await page.evaluate(() => ({
    height: Math.round(document.querySelector(".summary-section").getBoundingClientRect().height),
    gridVisible: getComputedStyle(document.querySelector(".summary-grid")).display !== "none",
    canScroll:
      getComputedStyle(document.querySelector(".summary-grid")).overflowY === "auto" &&
      document.querySelector(".summary-grid").scrollHeight > document.querySelector(".summary-grid").clientHeight,
  }));
  await page.click("#toggleSummary");
  await page.waitForFunction(() => document.querySelector(".summary-section").classList.contains("is-collapsed"), null, {
    timeout: 5000,
  });

  await page.waitForFunction(
    () =>
      Number(document.querySelector("#matchCount").textContent) > 0 &&
      Array.from(document.querySelectorAll(".match-route")).every((el) =>
        el.textContent.includes("文件 1 ↔ 文件 3"),
      ),
    null,
    { timeout: 15000 },
  );
  const filteredPairBeforeClick = await page.evaluate(() => ({
    count: Number(document.querySelector("#matchCount").textContent),
    items: document.querySelectorAll(".match-item").length,
    routes: Array.from(document.querySelectorAll(".match-route")).map((el) => el.textContent.trim()),
  }));
  await page.click(".match-item");
  await page.waitForFunction(
    () => {
      const activeText = document.querySelectorAll(".sentence.is-active").length;
      const activeImages = document.querySelectorAll(".image-card.is-active").length;
      return activeText + activeImages >= 2;
    },
    null,
    { timeout: 5000 },
  );
  const titlesAfterFilteredClick = await page.evaluate(() =>
    Array.from(document.querySelectorAll(".doc-title")).map((el) => el.textContent.trim()),
  );

  await page.click('[data-window-row="1"] [data-select-window]');
  await page.dblclick('[data-file-doc="1"]');
  await page.waitForFunction(
    () =>
      Array.from(document.querySelectorAll(".doc-title")).some((el) => el.textContent.includes("doc1.docx")) &&
      Array.from(document.querySelectorAll(".doc-title")).some((el) => el.textContent.includes("doc2.docx")) &&
      !Array.from(document.querySelectorAll(".doc-title")).some((el) => el.textContent.includes("doc3.docx")),
    null,
    { timeout: 5000 },
  );
  await page.waitForFunction(
    () =>
      document.querySelectorAll('.match-item[data-type="text"]').length > 0 &&
      document.querySelectorAll('.match-item[data-type="image"]').length > 0 &&
      Array.from(document.querySelectorAll(".match-route")).every((el) =>
        el.textContent.includes("文件 1 ↔ 文件 2"),
      ),
    null,
    { timeout: 15000 },
  );

  await page.click('.match-item[data-type="text"]');
  await page.waitForFunction(() => document.querySelectorAll(".sentence.is-active").length >= 2, null, {
    timeout: 5000,
  });
  const activeTextAfterClick = await page.locator(".sentence.is-active").count();

  await page.click('.match-item[data-type="image"]');
  await page.waitForFunction(() => document.querySelectorAll(".image-card.is-active").length >= 2, null, {
    timeout: 5000,
  });

  const result = await page.evaluate(() => ({
    title: document.title,
    docTitles: Array.from(document.querySelectorAll(".doc-title")).map((el) => el.textContent.trim()),
    fileNodes: document.querySelectorAll(".file-node.is-loaded").length,
    directoryNodes: document.querySelectorAll(".file-tree .file-node").length,
    taskRows: document.querySelectorAll(".task-row").length,
    activeTasks: document.querySelectorAll(".task-row.is-active").length,
    selectedWindowRows: document.querySelectorAll(".compare-slot.is-selected").length,
    selectedDocPanes: document.querySelectorAll(".doc-pane.is-selected").length,
    currentFileMarkers: document.querySelectorAll(".file-node.is-current-file").length,
    fileNodeMaxHeight: Math.max(
      ...Array.from(document.querySelectorAll(".file-node")).map((el) => Math.round(el.getBoundingClientRect().height)),
    ),
    fileWindowLinkVisible:
      document.querySelector(".file-node.is-window-a .file-node-badge")?.textContent.trim() === "A" &&
      document.querySelector(".file-node.is-window-b .file-node-badge")?.textContent.trim() === "B" &&
      document.querySelector(".compare-slot.is-window-a .compare-slot-label")?.textContent.trim() === "A" &&
      document.querySelector(".compare-slot.is-window-b .compare-slot-label")?.textContent.trim() === "B" &&
      Array.from(document.querySelectorAll(".file-node-meta")).some((el) => el.textContent.includes("窗口 A")),
    toggleButtonsIntegrated:
      ["#toggleLeftRail", "#toggleRightRail"].every((selector) => {
        const el = document.querySelector(selector);
        const position = getComputedStyle(el).position;
        return position !== "absolute" && position !== "fixed" && el.parentElement.classList.contains("rail-switch");
      }),
    paneSelects: document.querySelectorAll("[data-pane-select]").length,
    compareSlots: document.querySelectorAll(".compare-slot").length,
    openTabs: document.querySelectorAll("[data-open-tab]").length,
    hasLegacyTabText: document.body.textContent.includes("打开标签"),
    selections: Array.from(document.querySelectorAll("[data-pane-select]")).map((el) =>
      el.selectedOptions[0].textContent.trim(),
    ),
    docPanes: document.querySelectorAll(".doc-pane").length,
    matchCount: Number(document.querySelector("#matchCount").textContent),
    textMatches: document.querySelectorAll('.match-item[data-type="text"]').length,
    imageMatches: document.querySelectorAll('.match-item[data-type="image"]').length,
    analysisStats: window.__triDifferAnalysisStats || {},
    summaryHasPerfStats:
      Array.from(document.querySelectorAll(".summary-stat .stat-label")).some((el) => el.textContent.trim() === "实算") &&
      Array.from(document.querySelectorAll(".summary-stat .stat-label")).some((el) => el.textContent.trim() === "全量"),
    activeImages: document.querySelectorAll(".image-card.is-active").length,
    wordPages: document.querySelectorAll(".word-page").length,
    wordParagraphs: document.querySelectorAll(".word-paragraph").length,
    extractedParagraphCards: document.querySelectorAll(".paragraph-block, .paragraph-meta").length,
    fitZoom: Number.parseFloat(getComputedStyle(document.querySelector(".word-pages")).zoom),
    zoomOutput: document.querySelector("#zoomValue").textContent.trim(),
    firstPageWidth: Math.round(document.querySelector(".word-page").getBoundingClientRect().width),
    firstPageHeight: Math.round(document.querySelector(".word-page").getBoundingClientRect().height),
    firstPagePaddingLeft: Math.round(
      Number.parseFloat(getComputedStyle(document.querySelector(".word-page")).paddingLeft),
    ),
    firstPaneHasOwnHorizontalScroll:
      document.querySelector(".doc-body").scrollWidth > document.querySelector(".doc-body").clientWidth,
    firstPageFitsPane:
      document.querySelector(".word-page").getBoundingClientRect().width <=
        document.querySelector(".doc-body").clientWidth - 20 &&
      document.querySelector(".word-page").getBoundingClientRect().height <=
        document.querySelector(".doc-body").clientHeight - 20,
    sidebarOverflow:
      document.querySelector(".left-rail").scrollHeight > document.querySelector(".left-rail").clientHeight ||
      document.querySelector(".right-rail").scrollHeight > document.querySelector(".right-rail").clientHeight,
    sidebarHorizontalOverflow:
      document.querySelector(".left-rail").scrollWidth > document.querySelector(".left-rail").clientWidth ||
      document.querySelector(".right-rail").scrollWidth > document.querySelector(".right-rail").clientWidth ||
      document.querySelector(".file-slots").scrollWidth > document.querySelector(".file-slots").clientWidth ||
      document.querySelector(".match-list").scrollWidth > document.querySelector(".match-list").clientWidth ||
      document.querySelector(".summary-grid").scrollWidth > document.querySelector(".summary-grid").clientWidth,
    rightRailContainsIndex: !!document.querySelector(".right-rail .index-section"),
    rightRailContainsSummary: !!document.querySelector(".right-rail .summary-section"),
    summaryBeforeIndex:
      !!(
        document
          .querySelector(".summary-section")
          .compareDocumentPosition(document.querySelector(".index-section")) &
        Node.DOCUMENT_POSITION_FOLLOWING
      ),
    indexHeight: Math.round(document.querySelector(".index-section").getBoundingClientRect().height),
    summaryHeight: Math.round(document.querySelector(".summary-section").getBoundingClientRect().height),
    matchListHeight: Math.round(document.querySelector(".match-list").getBoundingClientRect().height),
    summaryCollapsed: document.querySelector(".summary-section").classList.contains("is-collapsed"),
    summaryCompactStats: document.querySelectorAll(".summary-compact .compact-stat").length,
    fileListScrolls:
      document.querySelector(".file-slots").scrollHeight >= document.querySelector(".file-slots").clientHeight,
    horizontalOverflow: document.documentElement.scrollWidth > document.documentElement.clientWidth,
  }));

  result.activeTextAfterClick = activeTextAfterClick;
  result.collapsedOverview = collapsedOverview;
  result.expandedOverview = expandedOverview;
  result.taskOneTitles = taskOneTitles;
  result.taskTwoTitles = taskTwoTitles;
  result.taskOneRestoredTitles = taskOneRestoredTitles;
  result.filteredPairBeforeClick = filteredPairBeforeClick;
  result.titlesAfterFilteredClick = titlesAfterFilteredClick;
  result.leftRailCollapsedWidthGain = widthAfterCollapse - widthBeforeCollapse;
  result.leftRailCollapsedWorked = widthAfterCollapse > widthBeforeCollapse + 240;
  result.rightRailCollapsedWidthGain = widthAfterRightCollapse - rightWidthBeforeCollapse;
  result.rightRailCollapsedWorked = widthAfterRightCollapse > rightWidthBeforeCollapse + 300;
  result.errors = errors;
  result.pairLimitRegression = await runPairLimitRegression(browser, root);
  await page.screenshot({ path: "/tmp/tri_differ_smoke/smoke.png", fullPage: true });
  await browser.close();

  if (errors.length) {
    throw new Error(errors.join("\n"));
  }
  if (result.title !== "Word 多文档对比" || result.fileNodes !== 4 || result.directoryNodes !== 4 || result.docPanes !== 2) {
    throw new Error(`Unexpected multi-document shell: ${JSON.stringify(result)}`);
  }
  if (
    result.paneSelects !== 2 ||
    result.compareSlots !== 2 ||
    result.selectedWindowRows !== 1 ||
    result.selectedDocPanes !== 1 ||
    result.currentFileMarkers !== 1 ||
    result.fileNodeMaxHeight > 38 ||
    !result.fileWindowLinkVisible ||
    result.openTabs !== 0 ||
    result.hasLegacyTabText
  ) {
    throw new Error(`Window selection controls are unclear or missing: ${JSON.stringify(result)}`);
  }
  if (
    result.taskRows !== 2 ||
    result.activeTasks !== 1 ||
    !result.taskOneTitles.some((title) => title.includes("doc1.docx")) ||
    !result.taskOneTitles.some((title) => title.includes("doc3.docx")) ||
    !result.taskTwoTitles.some((title) => title.includes("doc4.docx")) ||
    !result.taskOneRestoredTitles.some((title) => title.includes("doc1.docx")) ||
    !result.taskOneRestoredTitles.some((title) => title.includes("doc3.docx"))
  ) {
    throw new Error(`Task/window grouping did not preserve independent windows: ${JSON.stringify(result)}`);
  }
  if (
    result.filteredPairBeforeClick.count !== result.filteredPairBeforeClick.items ||
    result.filteredPairBeforeClick.count < 1 ||
    result.filteredPairBeforeClick.routes.some((route) => !route.includes("文件 1 ↔ 文件 3")) ||
    !result.titlesAfterFilteredClick.some((title) => title.includes("doc1.docx")) ||
    !result.titlesAfterFilteredClick.some((title) => title.includes("doc3.docx")) ||
    result.titlesAfterFilteredClick.some((title) => title.includes("doc2.docx") || title.includes("doc4.docx"))
  ) {
    throw new Error(`Match index is not scoped to the active window pair: ${JSON.stringify(result)}`);
  }
  if (
    result.pairLimitRegression.count < 1 ||
    result.pairLimitRegression.textItems < 1 ||
    result.pairLimitRegression.routes.some((route) => !route.includes("文件 1 ↔ 文件 3"))
  ) {
    throw new Error(`Text match limiting starved the active file pair: ${JSON.stringify(result)}`);
  }
  if (!result.leftRailCollapsedWorked) {
    throw new Error(`Left rail collapse did not return space to document panes: ${JSON.stringify(result)}`);
  }
  if (!result.rightRailCollapsedWorked) {
    throw new Error(`Right rail collapse did not return space to document panes: ${JSON.stringify(result)}`);
  }
  if (!result.toggleButtonsIntegrated) {
    throw new Error(`Rail toggle buttons are still visually detached from the layout: ${JSON.stringify(result)}`);
  }
  if (!result.rightRailContainsIndex || !result.rightRailContainsSummary) {
    throw new Error(`Overview and index are not in the right rail: ${JSON.stringify(result)}`);
  }
  if (result.matchCount < 2) {
    throw new Error(`Unexpected smoke result: ${JSON.stringify(result)}`);
  }
  const actualComparisons = result.analysisStats.textComparisons + result.analysisStats.imageComparisons;
  const naiveComparisons = result.analysisStats.textNaivePairs + result.analysisStats.imageNaivePairs;
  if (!result.summaryHasPerfStats || !(actualComparisons > 0) || !(actualComparisons < naiveComparisons)) {
    throw new Error(`Comparison indexing did not reduce candidate work: ${JSON.stringify(result)}`);
  }
  if (result.wordPages < 2 || result.wordParagraphs < 2 || result.extractedParagraphCards !== 0) {
    throw new Error(`Document is not rendered as Word-like pages: ${JSON.stringify(result)}`);
  }
  if (
    result.fitZoom >= 1 ||
    result.zoomOutput !== "适合页" ||
    !result.firstPageFitsPane ||
    result.firstPagePaddingLeft < 80 ||
    result.firstPaneHasOwnHorizontalScroll
  ) {
    throw new Error(`Word page dimensions/margins were not preserved: ${JSON.stringify(result)}`);
  }
  if (result.sidebarOverflow) {
    throw new Error(`Sidebar content overflows its container: ${JSON.stringify(result)}`);
  }
  if (result.sidebarHorizontalOverflow) {
    throw new Error(`Sidebar has horizontal overflow: ${JSON.stringify(result)}`);
  }
  if (!result.summaryBeforeIndex || result.indexHeight < 420 || result.matchListHeight < 320) {
    throw new Error(`Match index is not prominent enough: ${JSON.stringify(result)}`);
  }
  if (
    !result.summaryCollapsed ||
    result.summaryCompactStats !== 3 ||
    result.summaryHeight > 130 ||
    !result.collapsedOverview.gridHidden ||
    result.collapsedOverview.compactStats !== 3 ||
    !result.expandedOverview.gridVisible ||
    !result.expandedOverview.canScroll
  ) {
    throw new Error(`Overview section is not accessible as a collapsible panel: ${JSON.stringify(result)}`);
  }
  if (result.horizontalOverflow) {
    throw new Error(`Page has horizontal overflow outside document panes: ${JSON.stringify(result)}`);
  }
  console.log(JSON.stringify(result, null, 2));
}

async function runPairLimitRegression(browser, root) {
  const files = [
    "/tmp/tri_differ_smoke/doc5.docx",
    "/tmp/tri_differ_smoke/doc6.docx",
    "/tmp/tri_differ_smoke/doc7.docx",
  ];
  const page = await browser.newPage({ viewport: { width: 1200, height: 820 } });
  const errors = [];

  page.on("pageerror", (error) => errors.push(error.message));
  page.on("console", (message) => {
    if (message.type() === "error") errors.push(message.text());
  });

  await page.goto(pathToFileURL(path.join(root, "index.html")).href, { waitUntil: "load" });
  await page.setInputFiles("input[data-add-docs]", files);
  await page.waitForFunction(() => document.querySelectorAll(".file-node.is-loaded").length === 3, null, {
    timeout: 30000,
  });
  await page.click('[data-window-row="1"] [data-select-window]');
  await page.dblclick('[data-file-doc="2"]');
  await page.waitForFunction(
    () =>
      Array.from(document.querySelectorAll(".doc-title")).some((el) => el.textContent.includes("doc5.docx")) &&
      Array.from(document.querySelectorAll(".doc-title")).some((el) => el.textContent.includes("doc7.docx")),
    null,
    { timeout: 10000 },
  );
  await page.waitForFunction(
    () =>
      Number(document.querySelector("#matchCount").textContent) > 0 &&
      Array.from(document.querySelectorAll(".match-route")).every((el) =>
        el.textContent.includes("文件 1 ↔ 文件 3"),
      ),
    null,
    { timeout: 30000 },
  );

  const result = await page.evaluate(() => ({
    count: Number(document.querySelector("#matchCount").textContent),
    textItems: document.querySelectorAll('.match-item[data-type="text"]').length,
    routes: Array.from(document.querySelectorAll(".match-route")).map((el) => el.textContent.trim()),
  }));
  await page.close();

  if (errors.length) {
    throw new Error(errors.join("\n"));
  }
  return result;
}

main().catch((error) => {
  console.error(error);
  process.exit(1);
});
