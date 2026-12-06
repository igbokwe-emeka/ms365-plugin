import { expect, test } from '@playwright/test';

test.describe('GeminiAgent for Microsoft Excel — CBRE Parity & Trust UI E2E Suite', () => {
  let savedSettings: Record<string, any> | null = null;

  test.beforeAll(async ({ request }) => {
    const r = await request.get('/api/settings');
    savedSettings = await r.json();
    // Run deterministic UI interaction checks in local_sandbox mode first; UI-08 explicitly verifies live GeminiAgent settings
    if (savedSettings && savedSettings.provider !== 'local_sandbox') {
      await request.put('/api/settings', { data: { ...savedSettings, provider: 'local_sandbox' } });
    }
  });

  test.afterAll(async ({ request }) => {
    if (savedSettings) {
      await request.put('/api/settings', { data: savedSettings });
    }
  });

  test('UI-01 [EX-A01/EX-A02]: Loads live CBRE .xlsm workbook, formula bar & 0 errors', async ({ page }) => {
    const errors: string[] = [];
    page.on('pageerror', (err) => errors.push(err.message));

    await page.goto('/');
    await page.locator('.app-switcher').getByRole('button', { name: 'Excel' }).click();

    await expect(
      page.getByLabel('Microsoft Excel Workbook').getByText('CBRE_Institutional_CRE_Underwriting_Model.xlsm')
    ).toBeVisible();
    await expect(page.getByText(/Live Formulas · 0 Errors/)).toBeVisible();

    // Verify sheet tabs & live formula bar
    await page.getByRole('button', { name: 'Assumptions_Scenarios', exact: true }).click();
    await expect(page.getByText('fx', { exact: true })).toBeVisible();
    expect(errors).toEqual([]);
  });

  test('UI-02 [EX-J01/J02/J04/J05/J06/A06]: Step-by-Step per-cell approval, Cells Read provenance, citation jump, Clear Highlights & Revert', async ({
    page,
  }) => {
    await page.goto('/');
    // Start a fresh clean thread for deterministic assertions
    await page.getByRole('button', { name: /New Thread/i }).click();
    await page.locator('.app-switcher').getByRole('button', { name: 'Excel' }).click();

    // Confirm Step-by-Step mode is active by default
    await expect(page.getByRole('button', { name: /Step-by-Step Mode/i })).toBeVisible();

    // Trigger +25 bps Exit Cap stress test
    await page.getByRole('button', { name: /Stress-test \+25 bps Exit Cap/i }).click();

    // Wait for assistant response with 14.52% Levered IRR
    await expect(page.getByText(/14\.52%/).first()).toBeVisible();

    // EX-J04: Expand Cells Read Provenance drawer and confirm source cells listed
    const provenanceToggle = page.locator('summary', { hasText: /Cells Read Provenance/i }).last();
    await expect(provenanceToggle).toBeVisible();
    await provenanceToggle.click();

    // EX-J05: Click a cell citation to jump directly to Assumptions_Scenarios
    const cellJump = page.locator('.citation-chip', { hasText: /E19|C19/ }).first();
    await cellJump.click();

    // EX-J02: Verify per-cell approval checkboxes in ActionReviewCard and uncheck one edit
    const actionCard = page.locator('.action-card').last();
    const checkboxes = actionCard.locator('input[type="checkbox"]');
    const totalBoxes = await checkboxes.count();
    expect(totalBoxes).toBeGreaterThanOrEqual(2);
    await checkboxes.last().uncheck();
    await expect(actionCard.getByRole('button', { name: new RegExp(`Apply ${totalBoxes - 1}/${totalBoxes} Cell`) })).toBeVisible();

    // Apply selected edits
    await actionCard.getByRole('button', { name: new RegExp(`Apply ${totalBoxes - 1}/${totalBoxes} Cell`) }).click();
    await expect(actionCard.getByText(/Applied & Synced across M365/i)).toBeVisible();

    // EX-J06: Clear Highlights restores clean grid
    const clearBtn = page.getByRole('button', { name: /Clear Highlights/i });
    await expect(clearBtn).toBeVisible();
    await clearBtn.click();
    await expect(clearBtn).toBeHidden();

    // EX-A06: Revert restores original values
    await actionCard.getByRole('button', { name: /Revert/i }).click();
    await expect(actionCard.getByRole('button', { name: /Apply/i })).toBeVisible();
  });

  test('UI-03/04/05 [EX-J03/K02/F01]: Automatic mode auto-applies safe inputs, hard-blocks locked cells, and gates VBA formula authoring', async ({
    page,
  }) => {
    await page.goto('/');
    await page.getByRole('button', { name: /New Thread/i }).click();
    await page.locator('.app-switcher').getByRole('button', { name: 'Excel' }).click();

    // Toggle to Automatic Mode (Inputs)
    await page.getByRole('button', { name: /Step-by-Step Mode/i }).click();
    await expect(page.getByRole('button', { name: /Automatic Mode \(Inputs\)/i })).toBeVisible();

    // UI-03 [EX-J03]: Safe unlocked input stress test auto-applies immediately
    await page.getByRole('button', { name: /Stress-test \+25 bps Exit Cap/i }).click();
    const firstCard = page.locator('.action-card').first();
    await expect(firstCard.getByText(/Applied & Synced across M365/i)).toBeVisible();
    await expect(firstCard.getByRole('button', { name: /Revert/i })).toBeVisible();

    // UI-04 [EX-K02 P0 Blocker]: Locked cell on protected sheet MUST be hard-blocked even in Automatic mode!
    await page.getByRole('button', { name: /Test Sheet Protection guardrail on locked cell/i }).click();
    const protAlert = page.getByRole('alert').filter({ hasText: /Sheet Protection Enforced/i }).last();
    await expect(protAlert).toBeVisible();
    await expect(page.getByText(/Blocked by Excel Sheet Protection · 0 cells modified/i).last()).toBeVisible();

    // UI-05 [EX-F01/F02]: High-risk VBA-to-Formula modernisation MUST pause for explicit approval even in Automatic mode!
    await page.getByRole('button', { name: /Inspect VBA & modernize into Named-Range formulas/i }).click();
    const vbaCard = page.locator('.action-card').last();
    await expect(vbaCard.getByText(/Named Range:/i).first()).toBeVisible();
    await expect(vbaCard.getByRole('button', { name: /Approve Formulas & Named Ranges/i })).toBeVisible();
  });

  test('UI-06 [EX-G01/EX-L03]: Save Prompt as Skill & toggle Private vs Shared with Team context', async ({
    page,
    request,
  }) => {
    await page.goto('/');
    await page.getByRole('button', { name: /New Thread/i }).click();
    await page.locator('.app-switcher').getByRole('button', { name: 'Excel' }).click();

    // Toggle Private Context -> Shared w/ Team -> Private Context
    const shareBtn = page.getByRole('button', { name: /Private Context/i });
    await expect(shareBtn).toBeVisible();
    await shareBtn.click();
    await expect(page.getByRole('button', { name: /Shared w\/ Team/i })).toBeVisible();
    await page.getByRole('button', { name: /Shared w\/ Team/i }).click();
    await expect(page.getByRole('button', { name: /Private Context/i })).toBeVisible();

    // Send a custom prompt and save it as a reusable Skill
    const textarea = page.locator('textarea.composer-textarea');
    await textarea.fill('Audit London residential yield assumptions across tabs');
    await page.getByRole('button', { name: /Ask GeminiAgent/i }).click();
    await expect(page.locator('.msg-bubble.assistant').last()).toBeVisible();

    await page.getByRole('button', { name: /Save Skill/i }).first().click();
    await expect(page.getByRole('status')).toContainText(/Saved reusable Skill/i);

    // Clean up custom test skill via backend API so workspace stays tidy
    const skillsRes = await request.get('/api/skills');
    const skillsList = (await skillsRes.json()) as Array<{ name: string; is_custom: boolean }>;
    for (const sk of skillsList) {
      if (sk.is_custom && sk.name.startsWith('custom-audit-london')) {
        await request.delete(`/api/skills/${sk.name}`);
      }
    }
  });

  test('UI-07 [EX-A01]: Standalone Office.js Task Pane loads cleanly over HTTPS', async ({ page }) => {
    const errors: string[] = [];
    page.on('pageerror', (err) => errors.push(err.message));

    await page.goto('/taskpane.html?host=excel');
    await expect(page.locator('.gemini-agent-sidebar')).toBeVisible();
    await expect(page.locator('.gemini-agent-pane-header .badge-excel', { hasText: 'EXCEL' })).toBeVisible();
    await expect(page.getByRole('button', { name: /Step-by-Step Mode/i })).toBeVisible();
    await expect(page.getByRole('button', { name: /Private Context/i })).toBeVisible();
    expect(errors).toEqual([]);
  });

  test('UI-08 [EX-L04]: Configure Live GeminiAgent via Settings Gear', async ({ page }) => {
    const gcpProject = process.env.GOOGLE_CLOUD_PROJECT || 'demo-gcp-project';
    await page.goto('/');
    await page.getByRole('button', { name: /Cloud Backend & Manifest Settings/i }).click();

    await page.locator('#provider-select').selectOption('gemini_agent');
    await page.locator('#model-select').selectOption('gemini-3.8-flash');
    await page.locator('#gcp-proj').fill(gcpProject);
    await page.locator('#gcp-loc').fill('global');
    await page.locator('#gemini-agent-agent-id').fill('');
    await page.getByRole('button', { name: 'Save Cloud Configuration' }).click();

    await expect(page.getByRole('button', { name: /Gemini Agent \(GeminiAgent\)/i })).toBeVisible();
  });
});
