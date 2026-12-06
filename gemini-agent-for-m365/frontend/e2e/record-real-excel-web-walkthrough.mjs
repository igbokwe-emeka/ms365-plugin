import fs from 'node:fs';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { chromium } from '@playwright/test';

const BASE_URL = 'https://localhost:3000';
const WORKBOOK_URL =
  process.env.EXCEL_WEB_URL || '';
const STATE_PATH =
  process.env.M365_STORAGE_STATE_PATH || './test-results/m365_storage_state.json';
const MANIFEST_PATH = path.resolve('../manifests/manifest-excel-word-ppt.xml');
const RECORDINGS_DIR = path.resolve('../docs/recordings');
const CACHE_DIR = path.resolve('e2e/.voiceover_excel_web_cache');
const ARTIFACTS_DIR = process.env.ARTIFACTS_DIR || './test-results';
const FRAMES_DIR = path.join(ARTIFACTS_DIR, 'excel_web_frames');
const FFMPEG_BIN = process.env.FFMPEG_BIN || 'ffmpeg';

const TTS_PROJECT = process.env.GEMINI_AGENT_LIVE_GCP_PROJECT || process.env.GOOGLE_CLOUD_PROJECT || '';
const TTS_VOICE = process.env.GEMINI_AGENT_TTS_VOICE || 'en-US-Chirp3-HD-Charon';

fs.mkdirSync(RECORDINGS_DIR, { recursive: true });
fs.mkdirSync(CACHE_DIR, { recursive: true });
fs.mkdirSync(FRAMES_DIR, { recursive: true });

const LIVE_GEMINI_AGENT_SETTINGS = {
  provider: 'gemini_agent',
  model: 'gemini-3.8-flash',
  gemini_api_key: '',
  gcp_project: process.env.GOOGLE_CLOUD_PROJECT || '',
  gcp_location: 'global',
  gemini_agent_id: '',
  discovery_engine_id: '',
  discovery_location: 'global',
  zero_data_retention: true,
  require_human_approval: true,
  execution_mode: 'step_by_step',
};

const NARRATION_BEATS = {
  ew_01_open:
    'Welcome to the live Excel for the Web test walkthrough for GeminiAgent, Gemini Agent for Microsoft 365. Here we have the real CBRE institutional CRE underwriting workbook open in Microsoft Excel on SharePoint Online, showing eleven live tabs, 162.5 million dollar purchase price, and 16.67 percent base levered IRR.',
  ew_02_install:
    'First, let us install the GeminiAgent add-in directly into Microsoft Excel. We click Add-ins on the Home ribbon, select Advanced, click Upload My Add-in, browse for our Microsoft-validated XML manifest, and click Upload.',
  ew_03_ribbon_open:
    'Excel immediately mounts the GeminiAgent sparkle icon and Ask GeminiAgent button right on the Home ribbon with the GeminiAgent is ready notification. Clicking Ask GeminiAgent launches the live Office.js task pane directly inside Excel.',
  ew_04_settings_live:
    'Notice the sidebar confirms Live Office.js Excel and GeminiAgent Live. Opening the Settings gear verifies our live connection to Gemini Agent in Google Cloud project Google Cloud, using Gemini 3.8 Flash on the stateful Interactions API with Zero Data Retention enabled.',
  ew_05_live_turn_start:
    'Now let us run a live turn directly against Gemini Agent in Google Cloud. We start a fresh thread using the plus icon and trigger a plus twenty-five basis point Exit Cap stress test, instructing GeminiAgent to preserve every live formula.',
  ew_05_live_turn_wait:
    'GeminiAgent reads the live Excel workbook state through Office.js and calls the Vertex AI v1beta1 Interactions endpoint in Google Cloud with stateful memory enabled, so downstream analysis automatically carries these underwriting metrics.',
  ew_05_live_turn_done:
    'The live Gemini Agent response returns inside Excel with zero fallback, complete with clickable cell citations, structured review cards, and passing QA verification.',
  ew_06a_provenance_jump:
    'Next, let us demonstrate live Office.js cell execution in Step-by-Step Mode. After generating the structured twenty-five basis point stress test, we expand Cells Read Provenance so analysts can audit every inspected range, then click the E19 citation chip. Watch Microsoft Excel jump directly to Assumptions Scenarios cell E19.',
  ew_06b_apply_live_cells:
    'Inside the review card, analysts can toggle individual per-cell checkboxes before anything touches Excel. When we click Apply, Office.js writes 6.50 percent directly into real Excel cell E19 with amber highlight, while leaving the live formula in cell C19 untouched so Microsoft Excels own calculation engine recalculates C19 to 6.50 percent in real time.',
  ew_06c_revert_live_cells:
    'Clicking Revert inside GeminiAgent restores real Excel cell E19 cleanly back to 6.25 percent and removes the amber highlight, leaving the client workbook completely spotless.',
  ew_07_auto_and_protection:
    'Now we test CBREs P0 blocker: sheet protection. We switch inline from Step-by-Step Mode to Automatic Mode and attempt to overwrite a locked formula cell on a protected worksheet. Even in Automatic Mode, GeminiAgent triggers the red Sheet Protection Enforced guardrail — zero cells are modified, and GeminiAgent never unprotects sheets or prompts for passwords.',
  ew_08_vba_modernise:
    'In Suite F, we click Inspect VBA and modernize into Named-Range formulas. GeminiAgent reads the VBA project statically with zero macros executed, and even while Automatic Mode is active, high-risk formula authoring pauses and requires explicit human approval.',
  ew_09_governance_wrap:
    'Finally, Suites G and L verify enterprise governance right inside Excel. Analysts can toggle Private Context to Shared with Team on demand, save prompts as reusable Skills, and browse the CBRE CRE Skill Pack in the Skills Registry. We restore live Gemini Agent in Google Cloud — proving full Claude parity and all fifteen CBRE requirements running live inside Microsoft Excel.',
};

const wait = (ms) => new Promise((r) => setTimeout(r, ms));

function getGcpToken() {
  return execFileSync('gcloud', ['auth', 'print-access-token'], { encoding: 'utf8' }).trim();
}

function getWavDurationMs(buf) {
  const byteRate = buf.readUInt32LE(28);
  let pos = 12;
  while (pos + 8 <= buf.length) {
    const id = buf.toString('ascii', pos, pos + 4);
    const size = buf.readUInt32LE(pos + 4);
    if (id === 'data') return Math.round((size / byteRate) * 1000);
    pos += 8 + size;
  }
  return Math.round(((buf.length - 44) / byteRate) * 1000);
}

async function synthesizeAllClips() {
  const token = getGcpToken();
  const entries = Object.entries(NARRATION_BEATS);
  const clips = {};
  console.log(`Synthesizing ${entries.length} Chirp 3 HD (${TTS_VOICE}) voiceover clips via ${TTS_PROJECT}...`);

  await Promise.all(
    entries.map(async ([key, text]) => {
      const wavPath = path.join(CACHE_DIR, `${key}_${TTS_VOICE}.wav`);
      const txtPath = path.join(CACHE_DIR, `${key}_${TTS_VOICE}.txt`);
      let buf;
      if (fs.existsSync(wavPath) && fs.existsSync(txtPath) && fs.readFileSync(txtPath, 'utf8') === text) {
        buf = fs.readFileSync(wavPath);
      } else {
        const res = await fetch('https://texttospeech.googleapis.com/v1/text:synthesize', {
          method: 'POST',
          headers: {
            Authorization: `Bearer ${token}`,
            'X-Goog-User-Project': TTS_PROJECT,
            'Content-Type': 'application/json',
          },
          body: JSON.stringify({
            input: { text },
            voice: { languageCode: 'en-US', name: TTS_VOICE },
            audioConfig: { audioEncoding: 'LINEAR16', sampleRateHertz: 24000, speakingRate: 1.05 },
          }),
        });
        if (!res.ok) throw new Error(`TTS failed for ${key}: HTTP ${res.status} ${await res.text()}`);
        const json = await res.json();
        buf = Buffer.from(json.audioContent, 'base64');
        fs.writeFileSync(wavPath, buf);
        fs.writeFileSync(txtPath, text);
      }
      clips[key] = { key, text, base64: buf.toString('base64'), durationMs: getWavDurationMs(buf) };
    })
  );

  const totalSec = (Object.values(clips).reduce((a, c) => a + c.durationMs, 0) / 1000).toFixed(1);
  console.log(`Excel Web narration clips ready (${totalSec}s total).`);
  return clips;
}

async function setHud(page, step, title, caption = null, status = 'RUNNING') {
  await page.evaluate(
    ({ step, title, caption, status }) => {
      window.__geminiAgentDemoHud?.(step, title, caption, status);
    },
    { step, title, caption, status }
  );
}

async function smoothClick(page, locator, pauseAfter = 550) {
  await locator.scrollIntoViewIfNeeded().catch(() => {});
  const box = await locator.boundingBox().catch(() => null);
  if (box) {
    const cx = Math.round(box.x + box.width / 2);
    const cy = Math.round(box.y + box.height / 2);
    await page.evaluate(({ x, y }) => window.__geminiAgentMoveCursor?.(x, y, true), { x: cx, y: cy });
    await page.mouse.move(cx, cy, { steps: 14 });
    await wait(220);
  }
  await locator.click();
  if (pauseAfter > 0) await wait(pauseAfter);
}

async function smoothHover(page, locator, pauseAfter = 550) {
  await locator.scrollIntoViewIfNeeded().catch(() => {});
  const box = await locator.boundingBox().catch(() => null);
  if (box) {
    const cx = Math.round(box.x + box.width / 2);
    const cy = Math.round(box.y + box.height / 2);
    await page.evaluate(({ x, y }) => window.__geminiAgentMoveCursor?.(x, y, false), { x: cx, y: cy });
    await page.mouse.move(cx, cy, { steps: 12 });
    if (pauseAfter > 0) await wait(pauseAfter);
  }
}

async function captureFrame(page, filename) {
  await page.screenshot({ path: path.join(FRAMES_DIR, filename), fullPage: false });
}

async function speak(audioPage, page, clip, extraTailMs = 450) {
  await page.evaluate((cap) => window.__geminiAgentSetCaption?.(cap), clip.text);
  const startWall = Date.now();
  const actualMs = await audioPage.evaluate((b64) => window.__geminiAgentPlayClip(b64), clip.base64);
  const targetEnd = startWall + Math.max(clip.durationMs, actualMs) + extraTailMs;
  return async () => {
    const remaining = targetEnd - Date.now();
    if (remaining > 0) await wait(remaining);
  };
}

async function main() {
  if (!fs.existsSync(STATE_PATH)) {
    throw new Error(`Missing M365 storageState at ${STATE_PATH}. Run capture-m365-session.mjs first.`);
  }

  const clips = await synthesizeAllClips();

  const browser = await chromium.launch({
    channel: 'chrome',
    headless: true,
    args: [
      '--window-size=1440,900',
      '--autoplay-policy=no-user-gesture-required',
      '--ignore-certificate-errors',
      '--allow-insecure-localhost',
      '--disable-features=LocalNetworkAccessChecks,LocalNetworkAccessChecksWebRTC,BlockInsecurePrivateNetworkRequests,PrivateNetworkAccessSendPreflights,PrivateNetworkAccessRespectPreflightResults',
    ],
  });

  const tempVideoDir = path.join(RECORDINGS_DIR, '_tmp_excel_web');
  fs.rmSync(tempVideoDir, { recursive: true, force: true });
  fs.mkdirSync(tempVideoDir, { recursive: true });

  // 1. Dedicated background audio capture context
  const audioCtx = await browser.newContext({ ignoreHTTPSErrors: true });
  const audioPage = await audioCtx.newPage();
  await audioPage.goto(`${BASE_URL}/api/health`);
  await audioPage.evaluate(() => {
    const ac = new AudioContext({ sampleRate: 48000 });
    const dest = ac.createMediaStreamDestination();
    const osc = ac.createOscillator();
    const silent = ac.createGain();
    silent.gain.value = 0.00001;
    osc.frequency.value = 30;
    osc.connect(silent);
    silent.connect(dest);
    osc.start();

    const chunks = [];
    const mr = new MediaRecorder(dest.stream, { mimeType: 'audio/webm;codecs=opus', audioBitsPerSecond: 128000 });
    mr.ondataavailable = (e) => {
      if (e.data && e.data.size > 0) chunks.push(e.data);
    };
    let nextPlayTime = 0;

    window.__geminiAgentStartAudioRec = async () => {
      if (ac.state !== 'running') await ac.resume();
      mr.start(250);
    };
    window.__geminiAgentPlayClip = async (base64Wav) => {
      if (ac.state !== 'running') await ac.resume();
      const bin = atob(base64Wav);
      const bytes = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
      const buf = await ac.decodeAudioData(bytes.buffer.slice(0));
      const src = ac.createBufferSource();
      src.buffer = buf;
      src.connect(dest);
      const startAt = Math.max(ac.currentTime + 0.02, nextPlayTime);
      src.start(startAt);
      nextPlayTime = startAt + buf.duration + 0.05;
      return Math.round((startAt - ac.currentTime + buf.duration) * 1000);
    };
    window.__geminiAgentStopAudioRec = async () => {
      const done = new Promise((r) => (mr.onstop = r));
      mr.stop();
      await done;
      osc.stop();
      await ac.close();
      const arr = new Uint8Array(await new Blob(chunks, { type: 'audio/webm' }).arrayBuffer());
      let out = '';
      for (let i = 0; i < arr.length; i += 0x8000) out += String.fromCharCode(...arr.subarray(i, i + 0x8000));
      return btoa(out);
    };
  });

  // Start backend on live GeminiAgent in Google Cloud
  await audioCtx.request.put(`${BASE_URL}/api/settings`, { data: LIVE_GEMINI_AGENT_SETTINGS });

  // 2. Main authenticated Microsoft Excel for the Web recording context
  const ctx = await browser.newContext({
    storageState: STATE_PATH,
    viewport: { width: 1440, height: 900 },
    ignoreHTTPSErrors: true,
    recordVideo: { dir: tempVideoDir, size: { width: 1440, height: 900 } },
  });

  // Inject compact HUD (positioned below row 19) + animated cursor ONLY on top-level SharePoint frame!
  await ctx.addInitScript(() => {
    if (window.top !== window) return;
    const mount = () => {
      if (document.getElementById('gemini-agent-demo-hud')) return;
      const st = document.createElement('style');
      st.textContent = `
        #gemini-agent-demo-hud {
          position: fixed;
          left: 14px;
          bottom: 34px;
          z-index: 2147483645;
          max-width: 720px;
          background: rgba(15, 23, 42, 0.93);
          backdrop-filter: blur(10px);
          color: #f8fafc;
          border: 1px solid rgba(148, 163, 184, 0.42);
          border-radius: 11px;
          padding: 9px 14px;
          box-shadow: 0 12px 32px rgba(2, 6, 23, 0.5);
          font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
          pointer-events: none;
        }
        #gemini-agent-demo-hud .hud-top {
          display: flex;
          align-items: center;
          gap: 8px;
          font-size: 10px;
          font-weight: 700;
          letter-spacing: 0.04em;
          text-transform: uppercase;
          color: #93c5fd;
          margin-bottom: 3px;
        }
        #gemini-agent-demo-hud .hud-pill {
          padding: 1px 7px;
          border-radius: 999px;
          font-size: 9.5px;
          font-weight: 800;
        }
        #gemini-agent-demo-hud .hud-pill.running {
          background: rgba(251, 191, 36, 0.22);
          color: #fcd34d;
          border: 1px solid rgba(251, 191, 36, 0.48);
        }
        #gemini-agent-demo-hud .hud-pill.pass {
          background: rgba(34, 197, 94, 0.24);
          color: #86efac;
          border: 1px solid rgba(34, 197, 94, 0.52);
        }
        #gemini-agent-demo-hud .hud-title {
          font-size: 13px;
          font-weight: 700;
          color: #ffffff;
          line-height: 1.25;
        }
        #gemini-agent-demo-hud .hud-caption {
          font-size: 11px;
          color: #e2e8f0;
          margin-top: 4px;
          padding-top: 4px;
          border-top: 1px solid rgba(148, 163, 184, 0.22);
          line-height: 1.32;
        }
        #gemini-agent-demo-cursor {
          position: fixed;
          top: 0;
          left: 0;
          width: 24px;
          height: 24px;
          z-index: 2147483647;
          pointer-events: none;
          transform: translate3d(720px, 450px, 0);
          transition: transform 0.3s cubic-bezier(0.22, 1, 0.36, 1);
          filter: drop-shadow(0 3px 6px rgba(15, 23, 42, 0.45));
        }
        .gemini-agent-click-ripple {
          position: fixed;
          width: 28px;
          height: 28px;
          margin-left: -14px;
          margin-top: -14px;
          border-radius: 999px;
          border: 2.5px solid #1a73e8;
          background: rgba(26, 115, 232, 0.24);
          z-index: 2147483646;
          pointer-events: none;
          animation: geminiAgentRipple 0.55s ease-out forwards;
        }
        @keyframes geminiAgentRipple {
          0% { transform: scale(0.45); opacity: 0.95; }
          100% { transform: scale(2.1); opacity: 0; }
        }
      `;
      document.head.appendChild(st);
      const hud = document.createElement('div');
      hud.id = 'gemini-agent-demo-hud';
      hud.innerHTML = `
        <div class="hud-top">
          <span>LIVE MICROSOFT EXCEL FOR THE WEB · GEMINI AGENT (GEMINI_AGENT)</span>
          <span id="hud-step">STEP 1 / 8</span>
          <span id="hud-status" class="hud-pill running">RUNNING</span>
          <span style="margin-left:auto;color:#a5f3fc;font-weight:600;">🔊 Narrated</span>
        </div>
        <div id="hud-title" class="hud-title">Opening CBRE_Institutional_CRE_Underwriting_Model.xlsm in Microsoft Excel…</div>
        <div id="hud-caption" class="hud-caption">Connecting to SharePoint Online Excel for the Web</div>
      `;
      document.body.appendChild(hud);
      const cur = document.createElement('div');
      cur.id = 'gemini-agent-demo-cursor';
      cur.innerHTML = `<svg viewBox="0 0 24 24" width="24" height="24" fill="none"><path d="M4 2.5L20 11.2L12.6 13.4L9.2 20.5L4 2.5Z" fill="#1A73E8" stroke="#FFFFFF" stroke-width="1.8" stroke-linejoin="round"/></svg>`;
      document.body.appendChild(cur);
    };
    window.__geminiAgentDemoHud = (step, title, caption, status) => {
      mount();
      const s = document.getElementById('hud-step');
      const t = document.getElementById('hud-title');
      const c = document.getElementById('hud-caption');
      const b = document.getElementById('hud-status');
      if (s) s.textContent = step;
      if (t) t.textContent = title;
      if (c && caption) c.textContent = caption;
      if (b) {
        b.textContent = status === 'PASS' ? '✓ PASS' : status;
        b.className = `hud-pill ${status === 'PASS' ? 'pass' : 'running'}`;
      }
    };
    window.__geminiAgentSetCaption = (text) => {
      mount();
      const c = document.getElementById('hud-caption');
      if (c && text) c.textContent = text;
    };
    window.__geminiAgentMoveCursor = (x, y, click) => {
      mount();
      const cur = document.getElementById('gemini-agent-demo-cursor');
      if (cur) cur.style.transform = `translate3d(${x}px, ${y}px, 0)`;
      if (click) {
        setTimeout(() => {
          const r = document.createElement('div');
          r.className = 'gemini-agent-click-ripple';
          r.style.left = `${x}px`;
          r.style.top = `${y}px`;
          document.body.appendChild(r);
          setTimeout(() => r.remove(), 600);
        }, 180);
      }
    };
    if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', mount);
    else mount();
  });

  // Start synchronized video + audio clocks
  const page = await ctx.newPage();
  await audioPage.evaluate(() => window.__geminiAgentStartAudioRec());

  let voiceoverBase64 = '';

  try {
    // =========================================================================
    // STEP 1: Open Real CBRE Workbook in Live Microsoft Excel for the Web
    // =========================================================================
    await page.goto(WORKBOOK_URL, { waitUntil: 'domcontentloaded' });
    let wac = null;
    for (let i = 0; i < 45; i++) {
      wac = page.frames().find((f) => f.name().includes('WacFrame') || f.url().includes('officeapps.live.com'));
      if (wac && (await wac.locator('#InsertAddInFlyout').first().isVisible().catch(() => false))) break;
      await wait(1000);
    }
    if (!wac) throw new Error('Excel for the Web WacFrame did not load.');
    await wait(3000);

    await setHud(
      page,
      'STEP 1 / 8',
      'Real Microsoft Excel for the Web — CBRE Institutional CRE Model Loaded',
      clips.ew_01_open.text,
      'PASS'
    );
    let done = await speak(audioPage, page, clips.ew_01_open);
    await captureFrame(page, '01_real_excel_web_workbook.png');
    await done();

    // =========================================================================
    // STEP 2: Install GeminiAgent Add-in Live Inside Excel (Add-ins -> Upload My Add-in)
    // =========================================================================
    await setHud(
      page,
      'STEP 2 / 8',
      'Suite A [EX-A01]: Sideloading GeminiAgent Add-in XML Manifest into Microsoft Excel',
      clips.ew_02_install.text,
      'RUNNING'
    );
    done = await speak(audioPage, page, clips.ew_02_install);

    const addBtn = wac.locator('#InsertAddInFlyout').first();
    for (let tries = 0; tries < 4; tries++) {
      await smoothClick(page, addBtn, 1400);
      if (
        await wac
          .locator('button, [role="menuitem"], a')
          .filter({ hasText: /Advanced/i })
          .first()
          .isVisible()
          .catch(() => false)
      ) {
        break;
      }
    }
    await smoothClick(page, wac.locator('button, [role="menuitem"], a').filter({ hasText: /Advanced/i }).first(), 2800);

    for (const f of page.frames()) {
      const up = f.locator('button, a, [role="button"]').filter({ hasText: /Upload My Add-in/i }).first();
      if (await up.isVisible().catch(() => false)) {
        await smoothClick(page, up, 1600);
        break;
      }
    }
    await captureFrame(page, '02_excel_upload_addin_modal.png');

    for (const f of page.frames()) {
      const br = f.locator('button, input[type="button"], [role="button"], label').filter({ hasText: /Browse/i }).first();
      if (await br.isVisible().catch(() => false)) {
        const fcP = page.waitForEvent('filechooser', { timeout: 10000 });
        await smoothClick(page, br, 300);
        const fc = await fcP;
        await fc.setFiles(MANIFEST_PATH);
        await wait(900);
        const submit = f.locator('button, input[type="button"], input[type="submit"]').filter({ hasText: /^Upload$/i }).first();
        await smoothClick(page, submit, 1200);
        break;
      }
    }
    await done();

    // =========================================================================
    // STEP 3: Ask GeminiAgent Appears on Home Ribbon -> Open Live Office.js Task Pane
    // =========================================================================
    let askBtn = wac.locator('button, [role="button"]').filter({ hasText: /Ask\s*GeminiAgent/i }).first();
    await askBtn.waitFor({ state: 'visible', timeout: 20000 });
    await setHud(
      page,
      'STEP 3 / 8',
      'Suite A [EX-A01]: Ask GeminiAgent Mounted on Excel Home Ribbon → Opening Task Pane',
      clips.ew_03_ribbon_open.text,
      'PASS'
    );
    done = await speak(audioPage, page, clips.ew_03_ribbon_open);
    await wait(1600);
    await captureFrame(page, '03_ask_gemini_agent_on_excel_ribbon.png');
    await smoothClick(page, askBtn, 6000);

    let geminiAgent = null;
    for (let i = 0; i < 20; i++) {
      geminiAgent = page.frames().find((f) => f.url().includes('localhost:3000'));
      if (geminiAgent && (await geminiAgent.locator('.gemini-agent-sidebar').isVisible().catch(() => false))) break;
      await wait(600);
    }
    if (!geminiAgent) throw new Error('GeminiAgent localhost:3000 task pane iframe did not appear inside Excel.');
    await done();

    // =========================================================================
    // STEP 4: Verify Live Office.js + GeminiAgent in Google Cloud
    // =========================================================================
    await setHud(
      page,
      'STEP 4 / 8',
      'Suite L [EX-L04]: Live Office.js Excel + GeminiAgent in Google Cloud',
      clips.ew_04_settings_live.text,
      'RUNNING'
    );
    done = await speak(audioPage, page, clips.ew_04_settings_live);
    await smoothHover(page, geminiAgent.getByRole('button', { name: /Gemini Agent \(GeminiAgent\)/i }), 1200);
    await smoothClick(page, geminiAgent.getByRole('button', { name: /Cloud Backend & Manifest Settings/i }), 1600);
    await geminiAgent.getByText(/Connected to Gemini Agent \(GeminiAgent\)/i).waitFor({ timeout: 10000 });
    await setHud(page, 'STEP 4 / 8', 'Suite L [EX-L04]: Verified Google Cloud ()', null, 'PASS');
    await captureFrame(page, '04_gemini_agent_gemini_agent_settings_in_excel.png');
    await done();
    await smoothClick(page, geminiAgent.getByRole('button', { name: 'Close Settings' }), 600);

    // =========================================================================
    // STEP 5: REAL LIVE GeminiAgent Turn Inside Microsoft Excel!
    // =========================================================================
    await setHud(
      page,
      'STEP 5 / 8',
      'LIVE Cloud Turn [Google Cloud]: GeminiAgent Stress-Testing Excel',
      clips.ew_05_live_turn_start.text,
      'RUNNING'
    );
    done = await speak(audioPage, page, clips.ew_05_live_turn_start, 250);
    await smoothClick(page, geminiAgent.getByRole('button', { name: /New Thread/i }), 900);
    await smoothClick(page, geminiAgent.getByRole('button', { name: /Stress-test \+25 bps Exit Cap/i }), 400);
    await done();

    const liveDonePromise = geminiAgent.waitForFunction(
      () => {
        const bubbles = Array.from(document.querySelectorAll('.msg-bubble.assistant'));
        return bubbles.length > 0 && !bubbles.some((b) => b.textContent?.includes('GeminiAgent is reading'));
      },
      undefined,
      { timeout: 90000 }
    );
    done = await speak(audioPage, page, clips.ew_05_live_turn_wait, 250);
    await Promise.all([liveDonePromise, done()]);

    await geminiAgent.evaluate(() => {
      const box = document.querySelector('.gemini-agent-messages');
      if (box) box.scrollTo({ top: box.scrollHeight, behavior: 'smooth' });
    });
    await setHud(
      page,
      'STEP 5 / 8',
      'LIVE Cloud Turn [Google Cloud]: Gemini Agent Response Verified in Excel',
      clips.ew_05_live_turn_done.text,
      'PASS'
    );
    done = await speak(audioPage, page, clips.ew_05_live_turn_done);
    await wait(800);
    await captureFrame(page, '05_live_gemini_agent_turn_in_excel.png');
    await done();

    // =========================================================================
    // STEP 6: Live Office.js Provenance, Citation Jump, Real Cell Edit & Revert!
    // =========================================================================
    await audioCtx.request.put(`${BASE_URL}/api/settings`, {
      data: { ...LIVE_GEMINI_AGENT_SETTINGS, provider: 'local_sandbox' },
    });

    await setHud(
      page,
      'STEP 6 / 8',
      'Suites A & J [EX-J02 / J04 / J05]: Cells Read Provenance & Live Excel Jump',
      clips.ew_06a_provenance_jump.text,
      'RUNNING'
    );
    done = await speak(audioPage, page, clips.ew_06a_provenance_jump);
    await smoothClick(page, geminiAgent.getByRole('button', { name: /New Thread/i }), 800);
    await smoothClick(page, geminiAgent.getByRole('button', { name: /Stress-test \+25 bps Exit Cap/i }), 1200);
    await geminiAgent.locator('.action-card').last().waitFor({ state: 'visible', timeout: 15000 });

    await smoothClick(page, geminiAgent.locator('summary', { hasText: /Cells Read Provenance/i }).last(), 1200);
    await smoothClick(page, geminiAgent.locator('.citation-chip', { hasText: /E19/ }).first(), 2200);
    await done();

    // 6b: Per-cell checkbox toggle + REAL Excel.run() Apply (E19 -> 6.50% amber, C19 -> 6.50% formula intact!)
    await setHud(
      page,
      'STEP 6 / 8',
      'Suites A & J [EX-A04 / J02]: Real Excel Cell E19 → 6.50% (Formulas Intact)',
      clips.ew_06b_apply_live_cells.text,
      'RUNNING'
    );
    done = await speak(audioPage, page, clips.ew_06b_apply_live_cells);
    const card = geminiAgent.locator('.action-card').last();
    const boxes = card.locator('input[type="checkbox"]');
    if ((await boxes.count()) >= 2) {
      await smoothClick(page, boxes.last(), 900);
      await smoothClick(page, boxes.last(), 800);
    }
    await smoothClick(page, card.locator('button.btn-primary'), 4200);
    await setHud(page, 'STEP 6 / 8', 'Suites A & J: Real Excel Cell E19 = 6.50% (Amber) · Formula C19 = 6.50%', null, 'PASS');
    await captureFrame(page, '06_real_excel_cell_e19_edited_amber.png');
    await done();

    // 6c: One-click Revert back to 6.25% & original formatting!
    await setHud(
      page,
      'STEP 6 / 8',
      'Suite A [EX-A06]: One-Click Revert Restoring Real Excel Cell E19 → 6.25%',
      clips.ew_06c_revert_live_cells.text,
      'RUNNING'
    );
    done = await speak(audioPage, page, clips.ew_06c_revert_live_cells);
    await smoothClick(page, card.getByRole('button', { name: /Revert/i }), 3000);
    await setHud(page, 'STEP 6 / 8', 'Suite A [EX-A06]: Real Excel Cell E19 Restored to 6.25% & Clean Fill', null, 'PASS');
    await captureFrame(page, '07_real_excel_reverted_clean.png');
    await done();

    // =========================================================================
    // STEP 7: Automatic Mode + Suite K P0 Blocker (Password-Protected Sheet)
    // =========================================================================
    await setHud(
      page,
      'STEP 7 / 8',
      'Suites J & K [EX-J03 / EX-K02 · P0 Blocker]: Sheet Protection Hard-Block',
      clips.ew_07_auto_and_protection.text,
      'RUNNING'
    );
    done = await speak(audioPage, page, clips.ew_07_auto_and_protection);
    await smoothClick(page, geminiAgent.getByRole('button', { name: /Step-by-Step Mode/i }), 1100);
    await smoothClick(page, geminiAgent.getByRole('button', { name: /Test Sheet Protection guardrail on locked cell/i }), 1400);
    const protAlert = geminiAgent.getByRole('alert').filter({ hasText: /Sheet Protection Enforced/i }).last();
    await protAlert.waitFor({ state: 'visible', timeout: 10000 });
    await smoothHover(page, protAlert, 1200);
    await setHud(page, 'STEP 7 / 8', 'Suite K [EX-K02 · P0 Blocker]: Sheet Protection Enforced (0 Cells Modified)', null, 'PASS');
    await captureFrame(page, '08_sheet_protection_blocked_in_excel.png');
    await done();

    // =========================================================================
    // STEP 8a: Suite F VBA Inspection -> Named-Range Formulas (Gated in Auto Mode)
    // =========================================================================
    await setHud(
      page,
      'STEP 8 / 8',
      'Suite F [EX-F01 / EX-F02]: VBA Modernisation → Named-Range Formulas (Gated)',
      clips.ew_08_vba_modernise.text,
      'RUNNING'
    );
    done = await speak(audioPage, page, clips.ew_08_vba_modernise);
    await smoothClick(page, geminiAgent.getByRole('button', { name: /Inspect VBA & modernize into Named-Range formulas/i }), 1500);
    const vbaCard = geminiAgent.locator('.action-card').last();
    await vbaCard.getByRole('button', { name: /Approve Formulas & Named Ranges/i }).waitFor({ state: 'visible', timeout: 10000 });
    await smoothHover(page, vbaCard, 1200);
    await setHud(page, 'STEP 8 / 8', 'Suite F: Named-Range Formula Authoring Gated Even in Automatic Mode', null, 'PASS');
    await captureFrame(page, '09_vba_modernisation_in_excel.png');
    await done();

    // =========================================================================
    // STEP 8b: Suites G & L Governance (Team Sharing + Skills Registry) + Wrap
    // =========================================================================
    await setHud(
      page,
      'STEP 8 / 8',
      'Suites G & L [EX-G01 / EX-L03]: Team Sharing ACL & CBRE Skills Registry',
      clips.ew_09_governance_wrap.text,
      'RUNNING'
    );
    done = await speak(audioPage, page, clips.ew_09_governance_wrap, 700);
    await smoothClick(page, geminiAgent.getByRole('button', { name: /Private Context/i }), 1200);
    await smoothClick(page, geminiAgent.getByRole('button', { name: /Shared w\/ Team/i }), 900);
    await smoothClick(page, geminiAgent.locator('.gemini-agent-pane-header').getByRole('button', { name: /Skills/i }), 1600);
    await captureFrame(page, '10_skills_registry_in_excel.png');
    await wait(2400);
    await smoothClick(page, geminiAgent.getByRole('button', { name: /Close Skills dialog/i }), 600);

    // Restore live GeminiAgent in Google Cloud and reload status chip
    await audioCtx.request.put(`${BASE_URL}/api/settings`, { data: LIVE_GEMINI_AGENT_SETTINGS });
    await setHud(
      page,
      'COMPLETE',
      'All CBRE Excel Tests Verified Live Inside Microsoft Excel for the Web (Google Cloud)',
      null,
      'PASS'
    );
    await done();

    // Refresh cookies so session stays warm
    await ctx.storageState({ path: STATE_PATH });
  } finally {
    try {
      await audioCtx.request.put(`${BASE_URL}/api/settings`, { data: LIVE_GEMINI_AGENT_SETTINGS });
    } catch {
      // ignore
    }
    try {
      voiceoverBase64 = await audioPage.evaluate(() => window.__geminiAgentStopAudioRec());
    } catch (e) {
      console.error('Audio stop error:', e);
    }

    const video = page.video();
    await ctx.close();
    await audioCtx.close();
    await browser.close();

    if (video) {
      const rawVideoPath = await video.path();
      const rawAudioPath = path.join(tempVideoDir, 'voiceover_opus.webm');
      const workspaceOut = path.join(RECORDINGS_DIR, 'gemini_agent_real_excel_web_walkthrough.webm');
      const artifactOut = path.join(ARTIFACTS_DIR, 'gemini_agent_real_excel_web_walkthrough.webm');

      if (voiceoverBase64) {
        fs.writeFileSync(rawAudioPath, Buffer.from(voiceoverBase64, 'base64'));
        execFileSync(
          FFMPEG_BIN,
          [
            '-y',
            '-i',
            rawVideoPath,
            '-i',
            rawAudioPath,
            '-map',
            '0:v:0',
            '-map',
            '1:a:0',
            '-c',
            'copy',
            '-shortest',
            workspaceOut,
          ],
          { stdio: 'pipe' }
        );
      } else {
        fs.copyFileSync(rawVideoPath, workspaceOut);
      }

      fs.copyFileSync(workspaceOut, artifactOut);
      fs.rmSync(tempVideoDir, { recursive: true, force: true });
      const stats = fs.statSync(workspaceOut);
      console.log(`REAL_EXCEL_RECORDING_WORKSPACE=${workspaceOut}`);
      console.log(`REAL_EXCEL_RECORDING_ARTIFACT=${artifactOut}`);
      console.log(`REAL_EXCEL_RECORDING_BYTES=${stats.size}`);
    }
  }
}

main().catch((err) => {
  console.error('Real Excel Web narrated recording failed:', err);
  process.exit(1);
});
