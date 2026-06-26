import { createRequire } from "node:module";
import path from "node:path";

const require = createRequire(import.meta.url);
function loadPlaywright() {
  try {
    return require("playwright");
  } catch (error) {
    const home = process.env.USERPROFILE || process.env.HOME;
    if (!home) throw error;
    const runtimeNodeModules = path.join(
      home,
      ".cache",
      "codex-runtimes",
      "codex-primary-runtime",
      "dependencies",
      "node",
      "node_modules",
    );
    const pnpmNodeModules = path.join(runtimeNodeModules, ".pnpm", "node_modules");
    process.env.NODE_PATH = [process.env.NODE_PATH, runtimeNodeModules, pnpmNodeModules].filter(Boolean).join(path.delimiter);
    require("node:module").Module._initPaths();
    return require("playwright");
  }
}

const { chromium } = loadPlaywright();

const BASE_URL = process.env.BASE_URL || "http://localhost:8787";
const CHROME_PATH = process.env.PLAYWRIGHT_CHROME_PATH || "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe";

function assert(condition, message) {
  if (!condition) throw new Error(message);
}

async function login(page, portal, role, password = "123456") {
  await page.goto(`${BASE_URL}/?portal=${portal}`, { waitUntil: "domcontentloaded" });
  await page.click("#login-open-btn");
  await page.selectOption("#role-select", role);
  await page.fill('input[name="username"]', role);
  await page.fill('input[name="password"]', password);
  await page.click('button[type="submit"]');
  await page.waitForSelector("#app-shell:not(.hidden)", { timeout: 10000 });
  await page.waitForTimeout(900);
}

async function visibleText(page, selector) {
  return page.locator(selector).filter({ hasText: /./ }).evaluateAll((nodes) => nodes.map((node) => node.textContent.trim()));
}

async function checkNoHorizontalOverflow(page, label) {
  const metrics = await page.evaluate(() => ({
    innerWidth: window.innerWidth,
    scrollWidth: document.documentElement.scrollWidth,
    bodyWidth: document.body.scrollWidth,
  }));
  const maxWidth = Math.max(metrics.scrollWidth, metrics.bodyWidth);
  assert(maxWidth <= metrics.innerWidth + 4, `${label} has horizontal overflow: ${JSON.stringify(metrics)}`);
}

async function checkPortal({ portal, role, viewport, expectedTitle, navItems, checks }) {
  console.log(`checking ${role} (${portal})...`);
  const browser = await chromium.launch({ headless: true, executablePath: CHROME_PATH });
  const page = await browser.newPage({ viewport });
  page.setDefaultTimeout(10000);
  const consoleErrors = [];
  const failedRequests = [];
  page.on("console", (msg) => {
    if (["error", "warning"].includes(msg.type())) consoleErrors.push(`${msg.type()}: ${msg.text()}`);
  });
  page.on("requestfailed", (request) => {
    failedRequests.push(`${request.method()} ${request.url()} ${request.failure()?.errorText || ""}`);
  });

  try {
    await login(page, portal, role);
    assert((await page.textContent("#view-title")).includes(expectedTitle), `${role} expected title ${expectedTitle}`);
    const visibleNav = await visibleText(page, "#portal-nav .nav-item:visible");
    for (const item of navItems) {
      assert(visibleNav.some((text) => text.includes(item)), `${role} missing nav item ${item}; got ${visibleNav.join(" / ")}`);
    }
    await checkNoHorizontalOverflow(page, `${role} initial`);

    for (const check of checks) {
      if (check.click) {
        await page.click(check.click);
        await page.waitForTimeout(250);
      }
      if (check.selector) {
        await page.waitForSelector(check.selector, { state: "visible", timeout: 8000 });
      }
      if (check.text) {
        const text = await page.locator(check.text.selector).innerText();
        assert(text.includes(check.text.includes), `${role} expected ${check.text.selector} to include ${check.text.includes}`);
      }
      await checkNoHorizontalOverflow(page, `${role} ${check.name}`);
    }

    return { portal, role, visibleNav, consoleErrors, failedRequests };
  } finally {
    await browser.close();
  }
}

async function main() {
  const results = [];
  results.push(await checkPortal({
    portal: "pc",
    role: "admin",
    viewport: { width: 1440, height: 900 },
    expectedTitle: "总览工作台",
    navItems: ["总览工作台", "机构准入", "用户身份", "仓管复核", "危化品台账", "文件存证", "智能研判", "合约源码"],
    checks: [
      { name: "institution", click: '[data-section="institution"]', selector: "#institution-form" },
      { name: "user", click: '[data-section="user"]', selector: "#user-role-form" },
      { name: "warehouse", click: '[data-section="warehouse"]', selector: "#warehouse-record-form" },
      { name: "chemical", click: '[data-section="chemical"]', selector: "#warning-review-list" },
      { name: "evidence", click: '[data-section="evidence"]', selector: "#evidence-verify-form" },
      { name: "source", click: '[data-section="source"]', selector: "#source-box" },
    ],
  }));

  results.push(await checkPortal({
    portal: "pc",
    role: "warehouse",
    viewport: { width: 1366, height: 820 },
    expectedTitle: "仓管工作台",
    navItems: ["仓管复核", "危化品台账", "文件存证"],
    checks: [
      { name: "warehouse", selector: "#warehouse-record-form" },
      { name: "chemical", click: '[data-section="chemical"]', selector: "#chemical-form" },
      { name: "evidence", click: '[data-section="evidence"]', selector: "#evidence-form" },
    ],
  }));

  results.push(await checkPortal({
    portal: "mobile",
    role: "inspector",
    viewport: { width: 390, height: 844 },
    expectedTitle: "现场看板",
    navItems: ["现场看板", "今日任务", "扫码核验", "巡检上报", "离线回执"],
    checks: [
      { name: "tasks", click: '[data-section="mobile-tasks"]', selector: '[data-mobile-section="mobile-tasks"] .task-board' },
      { name: "scan", click: '[data-section="mobile-scan"]', selector: '[data-mobile-section="mobile-scan"] .scan-console' },
      { name: "submit", click: '[data-section="mobile-submit"]', selector: "#mobile-submit-form" },
      { name: "offline", click: '[data-section="mobile-offline"]', selector: '[data-mobile-section="mobile-offline"] .offline-pack' },
    ],
  }));

  results.push(await checkPortal({
    portal: "regulator",
    role: "regulator",
    viewport: { width: 1440, height: 900 },
    expectedTitle: "监管总览",
    navItems: ["监管总览", "审计清单", "哈希校验", "风险热力图", "证据谱系", "报告目录"],
    checks: [
      { name: "audit", click: '[data-section="reg-audit"]', selector: "#audit-table" },
      { name: "verify", click: '[data-section="reg-verify"]', selector: "#verify-form" },
      { name: "risk", click: '[data-section="reg-risk"]', selector: "#risk-heatmap" },
      { name: "lineage", click: '[data-section="reg-lineage"]', selector: "#regulator-flow" },
      { name: "report", click: '[data-section="reg-report"]', selector: ".report-outline" },
    ],
  }));

  const consoleErrors = results.flatMap((item) => item.consoleErrors.map((error) => `${item.role}: ${error}`));
  const failedRequests = results.flatMap((item) => item.failedRequests.map((error) => `${item.role}: ${error}`));
  assert(consoleErrors.length === 0, `console warnings/errors found:\n${consoleErrors.join("\n")}`);
  assert(failedRequests.length === 0, `request failures found:\n${failedRequests.join("\n")}`);
  console.log(JSON.stringify({ ok: true, baseUrl: BASE_URL, results }, null, 2));
}

main().catch((error) => {
  console.error(error.stack || error.message);
  process.exitCode = 1;
});
