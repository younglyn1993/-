import { chromium } from "playwright";
import path from "node:path";
import fs from "node:fs/promises";
import os from "node:os";
import { execFile } from "node:child_process";
import { promisify } from "node:util";

const startUrl = "https://lms.ync.ac.kr/";
const chromePath = "C:\\Program Files\\Google\\Chrome\\Application\\chrome.exe";
const userLogin = process.env.YNC_USER_LOGIN;
const password = process.env.YNC_PASSWORD;
const downloadDir = path.resolve("downloads");
const desktopDir = path.join(os.homedir(), "Desktop");
const queryTimeoutMs = Number(process.env.QUERY_TIMEOUT_MS || 1800000);
const generalLoginText = "\uC77C\uBC18\uB85C\uADF8\uC778";
const loginButtonText = "\uB85C\uADF8\uC778";
const navigationLabels = [
  "\uAD00\uB9AC\uC790",
  "\uC601\uB0A8\uC774\uACF5\uB300\uD559\uAD50",
  "\uD559\uC2B5\uD604\uD669\uC870\uD68C",
];
const searchButtonText = "\uC870\uD68C\uD558\uAE30";
const execFileAsync = promisify(execFile);

if (!userLogin || !password) {
  throw new Error("Set YNC_USER_LOGIN and YNC_PASSWORD before running this script.");
}

async function clickTextAnywhere(page, text, timeout = 30000) {
  const deadline = Date.now() + timeout;

  while (Date.now() < deadline) {
    for (const frame of page.frames()) {
      const exactLocator = frame.getByText(text, { exact: true }).first();
      if (await exactLocator.count()) {
        await exactLocator.click();
        await page.waitForLoadState("networkidle", { timeout: 30000 }).catch(() => {});
        await page.waitForTimeout(2000);
        return;
      }

      const partialLocator = frame.getByText(text).first();
      if (await partialLocator.count()) {
        await partialLocator.click();
        await page.waitForLoadState("networkidle", { timeout: 30000 }).catch(() => {});
        await page.waitForTimeout(2000);
        return;
      }
    }
    await page.waitForTimeout(500);
  }

  throw new Error(`Could not find text: ${text}`);
}

async function extractPage(page, label) {
  const payload = await page.evaluate(() => ({
    url: location.href,
    title: document.title,
    text: (document.body.innerText || "").replace(/\s+/g, " ").trim().slice(0, 4000),
    inputs: Array.from(document.querySelectorAll("input")).map((input) => ({
      type: input.type,
      name: input.name,
      id: input.id,
      placeholder: input.placeholder,
    })),
    buttons: Array.from(document.querySelectorAll("button, a, input[type='submit']")).map((el) => ({
      tag: el.tagName.toLowerCase(),
      text: (el.textContent || el.value || "").replace(/\s+/g, " ").trim(),
      name: el.getAttribute("name") || "",
      id: el.id || "",
    })).filter((item) => item.text).slice(0, 40),
  }));
  console.log(`=== ${label} ===`);
  console.log(JSON.stringify(payload, null, 2));

  const framePayload = [];
  for (const frame of page.frames()) {
    try {
      framePayload.push({
        url: frame.url(),
        text: (await frame.locator("body").innerText().catch(() => "")).replace(/\s+/g, " ").trim().slice(0, 2000),
      });
    } catch {
      framePayload.push({
        url: frame.url(),
        text: "",
      });
    }
  }
  console.log(`=== ${label}-frames ===`);
  console.log(JSON.stringify(framePayload, null, 2));
}

async function waitForDownloadReady(frame, timeout = queryTimeoutMs) {
  const deadline = Date.now() + timeout;
  const downloadText = "\uC870\uD68C\uBAA9\uB85D \uC5D1\uC140 \uD30C\uC77C \uB2E4\uC6B4\uB85C\uB4DC";
  let lastProgress = "";

  while (Date.now() < deadline) {
    const status = await frame.evaluate((text) => {
      const bodyText = (document.body.innerText || "").replace(/\s+/g, " ").trim();
      const button = Array.from(document.querySelectorAll("button, a"))
        .find((el) => (el.textContent || "").replace(/\s+/g, " ").trim().includes(text));

      return {
        bodyText: bodyText.slice(0, 1000),
        hasDownloadButton: Boolean(button),
        downloadDisabled:
          button?.hasAttribute("disabled") ||
          button?.getAttribute("aria-disabled") === "true" ||
          button?.classList.contains("disabled") ||
          false,
        progressMatch: bodyText.match(/\[(\d+% \uC9C4\uD589\uC911)\]/)?.[1] || "",
      };
    }, downloadText);

    if (status.progressMatch && status.progressMatch !== lastProgress) {
      lastProgress = status.progressMatch;
      console.log(`=== learning-statistics-progress ${lastProgress} ===`);
    }

    if (status.hasDownloadButton && !status.downloadDisabled && !status.bodyText.includes("[0% \uC9C4\uD589\uC911]")) {
      return downloadText;
    }

    await new Promise((resolve) => setTimeout(resolve, 5000));
  }

  throw new Error("Timed out waiting for the Excel download button to become ready.");
}

const browser = await chromium.launch({
  headless: true,
  executablePath: chromePath,
});

await fs.mkdir(downloadDir, { recursive: true });

const context = await browser.newContext({
  acceptDownloads: true,
});
const page = await context.newPage();

await page.goto(startUrl, { waitUntil: "domcontentloaded", timeout: 120000 });
await page.waitForLoadState("networkidle", { timeout: 120000 }).catch(() => {});
await page.waitForTimeout(3000);

if (await page.getByText(generalLoginText, { exact: true }).count()) {
  await page.getByText(generalLoginText, { exact: true }).click();
  await page.waitForLoadState("networkidle", { timeout: 120000 }).catch(() => {});
  await page.waitForTimeout(3000);
}

const hasLoginForm = await page
  .locator("input[name='user_login'], input[name='password'], input[name='login_user_id'], input[name='login_user_password']")
  .count();
if (hasLoginForm) {
  if (await page.locator("input[name='user_login']").count()) {
    await page.locator("input[name='user_login']").fill(userLogin);
    await page.locator("input[name='password']").fill(password);
    await page.getByRole("button", { name: loginButtonText }).click();
  } else {
    await page.locator("input[name='login_user_id']").fill(userLogin);
    await page.locator("input[name='login_user_password']").fill(password);
    await page.getByText(loginButtonText, { exact: true }).click();
  }
  await page.waitForLoadState("networkidle", { timeout: 120000 }).catch(() => {});
  await page.waitForTimeout(5000);
}

await extractPage(page, "after-login");

for (const label of navigationLabels) {
  await clickTextAnywhere(page, label, 45000);
  await extractPage(page, `after-${label}`);
}

const learningFrame = page
  .frames()
  .find((frame) => frame.url().includes("/learningx/lti/admin/learning-statistics"));

if (!learningFrame) {
  throw new Error("Could not find the LearningX statistics frame.");
}

await learningFrame.getByText(searchButtonText, { exact: true }).click();
const downloadText = await waitForDownloadReady(learningFrame);

const learningResult = await learningFrame.evaluate(() => ({
  url: location.href,
  text: (document.body.innerText || "").replace(/\s+/g, " ").trim().slice(0, 5000),
  downloadButtons: Array.from(document.querySelectorAll("button, a"))
    .map((el) => (el.textContent || "").replace(/\s+/g, " ").trim())
    .filter((text) => text.includes("\uB2E4\uC6B4\uB85C\uB4DC")),
}));

console.log("=== learning-statistics-result ===");
console.log(JSON.stringify(learningResult, null, 2));

const downloadPromise = page.waitForEvent("download", { timeout: 120000 });
await learningFrame.getByRole("button", { name: downloadText }).click();
const download = await downloadPromise;
const suggestedFilename = download.suggestedFilename();
const downloadPath = path.join(downloadDir, suggestedFilename);
await download.saveAs(downloadPath);
await fs.mkdir(desktopDir, { recursive: true });
const desktopCsvPath = path.join(desktopDir, suggestedFilename);
await fs.copyFile(downloadPath, desktopCsvPath);

console.log("=== saved-download ===");
console.log(JSON.stringify({ suggestedFilename, downloadPath, desktopCsvPath }, null, 2));

const reportDate = process.env.REPORT_DATE || "";
const processArgs = ["-ExecutionPolicy", "Bypass", "-File", path.resolve("scripts/process-attendance.ps1"), downloadPath];
if (reportDate) {
  processArgs.push(reportDate);
}

const { stdout: processStdout } = await execFileAsync("powershell", processArgs, {
  cwd: process.cwd(),
});
console.log("=== processed-download ===");
console.log(processStdout.trim());

const processResult = JSON.parse(processStdout.trim());
const desktopXlsxPath = path.join(desktopDir, "전체 데이터.xlsx");
await fs.copyFile(processResult.outputFile, desktopXlsxPath);
console.log("=== copied-processed-workbook ===");
console.log(JSON.stringify({ outputFile: processResult.outputFile, desktopXlsxPath }, null, 2));

const riskArgs = ["-ExecutionPolicy", "Bypass", "-File", path.resolve("scripts/export-risk-attendance.ps1"), processResult.outputFile];
const { stdout: riskStdout } = await execFileAsync("powershell", riskArgs, {
  cwd: process.cwd(),
});
console.log("=== exported-risk-workbook ===");
console.log(riskStdout.trim());
const riskResult = JSON.parse(riskStdout.trim());
const desktopRiskPath = path.join(desktopDir, "F위험.xlsx");
await fs.copyFile(riskResult.outputFile, desktopRiskPath);
console.log("=== copied-risk-workbook ===");
console.log(JSON.stringify({ outputFile: riskResult.outputFile, desktopRiskPath }, null, 2));

await page.screenshot({ path: "attendance-status.png", fullPage: true });
await browser.close();



