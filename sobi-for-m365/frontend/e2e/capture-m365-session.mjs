import fs from 'node:fs';
import { chromium } from '@playwright/test';

const WORKBOOK_URL =
  'https://igbokwe-my.sharepoint.com/:x:/r/personal/ms365-admin_igbokwe_demo_altostrat_com/_layouts/15/doc2.aspx?sourcedoc=%7B50DA6F69-A6F9-439A-9D71-B93B70E5A3C0%7D&file=CBRE_Institutional_CRE_Underwriting_Model.xlsm&action=default&mobileredirect=true';
const STATE_PATH =
  '/Users/igbokwe/.gemini/jetski/brain/9528ec32-eb60-426e-a396-3f78103a6c21/scratch/m365_storage_state.json';
const PROFILE_DIR =
  '/Users/igbokwe/.gemini/jetski/brain/9528ec32-eb60-426e-a396-3f78103a6c21/scratch/excel-web-pw-profile';
const SCRATCH_DIR =
  '/Users/igbokwe/.gemini/jetski/brain/9528ec32-eb60-426e-a396-3f78103a6c21/scratch';

fs.mkdirSync(PROFILE_DIR, { recursive: true });

async function main() {
  const ctx = await chromium.launchPersistentContext(PROFILE_DIR, {
    channel: 'chrome',
    headless: false,
    viewport: { width: 1440, height: 900 },
    ignoreHTTPSErrors: true,
    args: [
      '--allow-insecure-localhost',
      '--disable-features=BlockInsecurePrivateNetworkRequests,PrivateNetworkAccessSendPreflights',
      '--window-size=1440,940',
    ],
  });

  const page = ctx.pages()[0] || (await ctx.newPage());
  await page.goto(WORKBOOK_URL, { waitUntil: 'domcontentloaded' });
  console.log('WAITING_FOR_SIGNIN_AND_EXCEL_LOAD...');

  // Poll up to 5 minutes until signed in and SharePoint Excel workbook iframe is loaded
  let wacFrame = null;
  for (let i = 0; i < 300; i++) {
    const url = page.url();
    if (url.includes('igbokwe-my.sharepoint.com') && url.includes('doc2.aspx')) {
      wacFrame = page
        .frames()
        .find((f) => f.name().includes('WacFrame') || f.url().includes('officeapps.live.com'));
      if (wacFrame) {
        const hasRibbon = await wacFrame
          .getByRole('button', { name: /Add-ins/i })
          .count()
          .catch(() => 0);
        if (hasRibbon > 0) {
          console.log('EXCEL_WEB_RIBBON_READY!');
          break;
        }
      }
    }
    await new Promise((r) => setTimeout(r, 1000));
  }

  if (!wacFrame) {
    throw new Error('Timed out waiting for Excel for the Web ribbon to load.');
  }

  // Save full session cookies (including session cookies!) + localStorage
  await ctx.storageState({ path: STATE_PATH });
  console.log('SAVED_STORAGE_STATE=', STATE_PATH);

  // Quick discovery: click Add-ins once and screenshot so we know exact Upload My Add-in selectors
  const addinsBtn = wacFrame.getByRole('button', { name: /Add-ins/i }).first();
  await addinsBtn.click();
  await page.waitForTimeout(2500);
  await page.screenshot({ path: `${SCRATCH_DIR}/excel_web_addins_menu.png` });

  const texts = await wacFrame
    .locator('button, [role="menuitem"], [role="button"], a')
    .allInnerTexts()
    .catch(() => []);
  console.log(
    'ADDINS_MENU_ITEMS=',
    texts.filter((t) => /add-in|more|upload|sobi|my add|developer/i.test(t)).slice(0, 30)
  );

  // Also check if "More Add-ins" is visible and click it to see dialog tabs/upload button
  const moreBtn = wacFrame.locator('button, [role="menuitem"], a').filter({ hasText: /More Add-ins|My Add-ins/i }).first();
  if (await moreBtn.isVisible().catch(() => false)) {
    await moreBtn.click();
    await page.waitForTimeout(3000);
    await page.screenshot({ path: `${SCRATCH_DIR}/excel_web_more_addins_dialog.png` });
    const allFrames = page.frames();
    console.log('ALL_FRAMES_IN_DIALOG=', allFrames.map((f) => ({ name: f.name(), url: f.url().slice(0, 100) })));
    for (const f of allFrames) {
      const fBtns = await f
        .locator('button, [role="tab"], [role="button"], a, label')
        .allInnerTexts()
        .catch(() => []);
      const hits = fBtns.filter((t) => /upload|my add-ins|manage|browse|file|custom/i.test(t));
      if (hits.length) console.log('DIALOG_HITS in', f.name() || f.url().slice(0, 50), '=', hits.slice(0, 20));
    }
  }

  // Re-save storageState cleanly before exit
  await ctx.storageState({ path: STATE_PATH });
  await ctx.close();
  console.log('CAPTURE_COMPLETE');
}

main().catch((e) => {
  console.error(e);
  process.exit(1);
});
