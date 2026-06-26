import { createRequire } from "node:module";
import fs from "node:fs";
import path from "node:path";

const require = createRequire(import.meta.url);

function loadPlaywright() {
  try {
    return require("playwright");
  } catch {
    const home = process.env.USERPROFILE || process.env.HOME;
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
const OUT = path.resolve("outputs", "fresh-assets-v2");
fs.mkdirSync(OUT, { recursive: true });

async function login(page, portal, role) {
  await page.goto(`${BASE_URL}/?portal=${portal}`, { waitUntil: "domcontentloaded" });
  await page.click("#login-open-btn");
  await page.selectOption("#role-select", role);
  await page.fill('input[name="username"]', role);
  await page.fill('input[name="password"]', "123456");
  await page.click('button[type="submit"]');
  await page.waitForSelector("#app-shell:not(.hidden)", { timeout: 10000 });
  await page.waitForTimeout(900);
}

async function shot(page, name) {
  await page.screenshot({ path: path.join(OUT, name), fullPage: true });
}

async function capture() {
  const browser = await chromium.launch({ headless: true, executablePath: CHROME_PATH });
  try {
    const home = await browser.newPage({ viewport: { width: 1440, height: 900 } });
    await home.goto(`${BASE_URL}/?portal=pc`, { waitUntil: "networkidle" });
    await shot(home, "01-login-home.png");
    await home.click("#login-open-btn");
    await home.waitForSelector("body.login-open");
    await shot(home, "02-login-panel.png");
    await home.close();

    const pc = await browser.newPage({ viewport: { width: 1440, height: 900 } });
    await login(pc, "pc", "admin");
    const pcSections = [
      ["overview", "03-pc-overview.png"],
      ["institution", "04-pc-institution.png"],
      ["user", "05-pc-user.png"],
      ["warehouse", "06-pc-warehouse.png"],
      ["chemical", "07-pc-chemical.png"],
      ["evidence", "08-pc-evidence.png"],
      ["intelligence", "09-pc-intelligence.png"],
      ["source", "10-pc-source.png"],
    ];
    for (const [section, filename] of pcSections) {
      const selector = `[data-section="${section}"]`;
      const button = pc.locator(selector).first();
      if (await button.count()) {
        await button.click();
        await pc.waitForTimeout(450);
      }
      await shot(pc, filename);
    }
    await pc.close();

    const mobile = await browser.newPage({ viewport: { width: 390, height: 844 } });
    await login(mobile, "mobile", "inspector");
    const mobileSections = [
      ["mobile-overview", "11-mobile-overview.png"],
      ["mobile-tasks", "12-mobile-tasks.png"],
      ["mobile-scan", "13-mobile-scan.png"],
      ["mobile-submit", "14-mobile-submit.png"],
      ["mobile-offline", "15-mobile-offline.png"],
    ];
    for (const [section, filename] of mobileSections) {
      const selector = `[data-section="${section}"]`;
      const button = mobile.locator(selector).first();
      if (await button.count()) {
        await button.click();
        await mobile.waitForTimeout(450);
      }
      await shot(mobile, filename);
    }
    await mobile.close();

    const regulator = await browser.newPage({ viewport: { width: 1440, height: 900 } });
    await login(regulator, "regulator", "regulator");
    const regSections = [
      ["reg-overview", "16-reg-overview.png"],
      ["reg-audit", "17-reg-audit.png"],
      ["reg-verify", "18-reg-verify.png"],
      ["reg-risk", "19-reg-risk.png"],
      ["reg-lineage", "20-reg-lineage.png"],
      ["reg-report", "21-reg-report.png"],
    ];
    for (const [section, filename] of regSections) {
      const selector = `[data-section="${section}"]`;
      const button = regulator.locator(selector).first();
      if (await button.count()) {
        await button.click();
        await regulator.waitForTimeout(450);
      }
      await shot(regulator, filename);
    }
    await regulator.close();
  } finally {
    await browser.close();
  }
  console.log(JSON.stringify({ ok: true, out: OUT }, null, 2));
}

capture().catch((error) => {
  console.error(error.stack || error.message);
  process.exitCode = 1;
});
