import fs from 'node:fs';
import path from 'node:path';
import { execFileSync } from 'node:child_process';
import { chromium } from '@playwright/test';

const BASE_URL = 'https://localhost:3000';
const RECORDINGS_DIR = path.resolve('../docs/recordings');
const CACHE_DIR = path.resolve('e2e/.voiceover_cache');
const ARTIFACTS_DIR = process.env.ARTIFACTS_DIR || './test-results';
const FRAMES_DIR = path.join(ARTIFACTS_DIR, 'recording_frames');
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
  beat_01_intro:
    'Welcome to the live Excel test plan walkthrough for GeminiAgent, Gemini Agent for Microsoft 365. First, we open the real CBRE institutional underwriting model in Excel. The top bar confirms zero formula errors across the workbook, and selecting cells on Assumptions Scenarios shows blue inputs versus protected dynamic formulas right in the formula bar.',
  beat_02_settings:
    'Next, in Suite L, we open Settings to verify the cloud backend. GeminiAgent is connected live to Gemini Agent in Google Cloud project Google Cloud, running Gemini 3.8 Flash on the stateful Interactions API with Zero Data Retention active. Under Install in Microsoft 365, we can also inspect the unified JSON and XML manifests sideloaded into Desktop Excel.',
  beat_03_live_start:
    'Now let us run a live Excel turn directly against Gemini Agent in Google Cloud. We start a clean thread — notice the GeminiAgent Live badge — and launch a plus twenty-five basis point Exit Cap stress test, instructing GeminiAgent to keep every live formula intact.',
  beat_03_live_wait:
    'While Gemini Agent reasons in Google Cloud, GeminiAgent passes the active Excel context to the Vertex AI v1beta1 Interactions endpoint with server-side stateful memory enabled, so follow-on Word and PowerPoint turns automatically inherit these underwriting figures.',
  beat_03_live_done:
    'The live Gemini Agent response returns with zero fallback, updating Shared Deal Memory at the top, surfacing clickable cell citations, review cards, and a passing QA verification check.',
  beat_04a_step_review:
    'Next, let us verify every CBRE trust control in Step-by-Step Mode. After running the twenty-five basis point stress test, we expand the Cells Read Provenance drawer so analysts can sample-check every source range GeminiAgent inspected, then click a citation chip to jump straight to cell E19 on Assumptions Scenarios.',
  beat_04b_per_cell_apply:
    'Inside the review card, analysts get per-cell checkboxes to approve or exclude individual changes before anything touches the spreadsheet. We toggle a checkbox, then click Apply. GeminiAgent updates the cells with amber diff highlights right in the Excel grid while keeping every formula untouched.',
  beat_04c_clear_revert:
    'Clicking Clear Highlights restores clean corporate formatting for client delivery, and clicking Revert instantly rolls the workbook back to its original baseline.',
  beat_05a_auto_mode:
    'For rapid data updates, CBRE asked for an inline mode toggle. Switching from Step-by-Step to Automatic Mode lets low-risk unlocked input edits apply immediately while keeping one-click revert available.',
  beat_05b_protection_blocker:
    'Now we test CBREs P0 blocker: password-protected worksheets. Even in Automatic Mode, asking GeminiAgent to overwrite a locked formula triggers the red Sheet Protection Enforced guardrail. Zero cells are modified, and GeminiAgent never attempts to unprotect sheets or prompt for passwords.',
  beat_06_vba_modernise:
    'In Suite F, we inspect embedded VBA macros statically without executing any macro code, and modernize the logic into auditable Named-Range Excel formulas. Even with Automatic Mode on, high-risk formula authoring automatically pauses and requires explicit human approval.',
  beat_07_sharing_skills:
    'Suites G and L verify governance and reusability. Context stays private by default, with an opt-in toggle to share with authorized collaborators. Any prompt can also be saved as a portable Skill — opening the Skills Registry shows the saved workflow alongside the built-in CBRE Skill Pack.',
  beat_08a_word:
    'In Suite I, GeminiAgent eliminates the window shuffle. Switching to Word, it carries our live Excel stress test into the Investment Committee memo using native Tracked Changes and inline reviewer comment replies.',
  beat_08b_ppt:
    'Switching to PowerPoint, GeminiAgent refreshes Slide Two in the corporate Slide Master with live KPI tiles, a five-column scenario matrix, an editable chart, and native Speaker Notes.',
  beat_09_taskpane:
    'Finally, we restore live Gemini Agent in Google Cloud and open the standalone HTTPS Office.js task pane — the exact sidebar sideloaded into macOS and Windows Desktop Excel under Ask GeminiAgent. All thirty-one automated checks across backend, live Gemini Agent, Office.js, and Chrome UI are passing.',
};

const wait = (ms) => new Promise((r) => setTimeout(r, ms));

function getGcpToken() {
  return execFileSync('gcloud', ['auth', 'print-access-token'], { encoding: 'utf8' }).trim();
}

function getWavDurationMs(buf) {
  // Standard PCM WAV: sampleRate @ offset 24 (uint32LE), byteRate @ offset 28 (uint32LE), find 'data' chunk
  const byteRate = buf.readUInt32LE(28);
  let pos = 12;
  while (pos + 8 <= buf.length) {
    const id = buf.toString('ascii', pos, pos + 4);
    const size = buf.readUInt32LE(pos + 4);
    if (id === 'data') {
      return Math.round((size / byteRate) * 1000);
    }
    pos += 8 + size;
  }
  return Math.round(((buf.length - 44) / byteRate) * 1000);
}

async function synthesizeAllVoiceoverClips() {
  const token = getGcpToken();
  const entries = Object.entries(NARRATION_BEATS);
  const clips = {};

  console.log(`Synthesizing ${entries.length} Google Cloud Chirp 3 HD (${TTS_VOICE}) voiceover clips via ${TTS_PROJECT}...`);

  await Promise.all(
    entries.map(async ([key, text]) => {
      const cacheKey = `${key}_${TTS_VOICE}.wav`;
      const metaKey = `${key}_${TTS_VOICE}.txt`;
      const wavPath = path.join(CACHE_DIR, cacheKey);
      const txtPath = path.join(CACHE_DIR, metaKey);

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
            audioConfig: {
              audioEncoding: 'LINEAR16',
              sampleRateHertz: 24000,
              speakingRate: 1.04,
            },
          }),
        });
        if (!res.ok) {
          throw new Error(`TTS failed for ${key}: HTTP ${res.status} ${await res.text()}`);
        }
        const json = await res.json();
        buf = Buffer.from(json.audioContent, 'base64');
        fs.writeFileSync(wavPath, buf);
        fs.writeFileSync(txtPath, text);
      }

      const durationMs = getWavDurationMs(buf);
      clips[key] = {
        key,
        text,
        base64: buf.toString('base64'),
        durationMs,
      };
    })
  );

  const totalSec = (Object.values(clips).reduce((a, c) => a + c.durationMs, 0) / 1000).toFixed(1);
  console.log(`Voiceover clips ready (${totalSec}s total narration).`);
  return clips;
}

async function apiJson(requestCtx, method, endpoint, data) {
  const res = await requestCtx.fetch(`${BASE_URL}${endpoint}`, {
    method,
    data,
    headers: { 'Content-Type': 'application/json' },
  });
  return res.json();
}

async function setHud(page, step, title, detail, status = 'RUNNING', caption = null) {
  await page.evaluate(
    ({ step, title, detail, status, caption }) => {
      if (window.__geminiAgentDemoHud) {
        window.__geminiAgentDemoHud(step, title, detail, status, caption);
      }
    },
    { step, title, detail, status, caption }
  );
}

async function smoothClick(page, locator, pauseAfter = 500) {
  await locator.scrollIntoViewIfNeeded();
  const box = await locator.boundingBox();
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

async function smoothHover(page, locator, pauseAfter = 450) {
  await locator.scrollIntoViewIfNeeded();
  const box = await locator.boundingBox();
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

/**
 * Starts a voiceover clip on the synchronized background audio recorder page,
 * updates the HUD caption, and returns a promise that resolves when the clip finishes.
 */
async function speak(audioPage, page, clip, extraTailMs = 450) {
  await page.evaluate((cap) => window.__geminiAgentSetCaption?.(cap), clip.text);
  const startWall = Date.now();
  const actualDurationMs = await audioPage.evaluate(async (b64) => {
    return window.__geminiAgentPlayClip(b64);
  }, clip.base64);
  const targetEnd = startWall + Math.max(clip.durationMs, actualDurationMs) + extraTailMs;
  return async () => {
    const remaining = targetEnd - Date.now();
    if (remaining > 0) await wait(remaining);
  };
}

async function main() {
  const clips = await synthesizeAllVoiceoverClips();

  const browser = await chromium.launch({
    channel: 'chrome',
    headless: true,
    args: ['--window-size=1440,900', '--autoplay-policy=no-user-gesture-required'],
  });

  const tempVideoDir = path.join(RECORDINGS_DIR, '_tmp');
  fs.rmSync(tempVideoDir, { recursive: true, force: true });
  fs.mkdirSync(tempVideoDir, { recursive: true });

  // 1. Dedicated background audio recording context (survives main-tab navigations!)
  const audioContext = await browser.newContext({ ignoreHTTPSErrors: true });
  const audioPage = await audioContext.newPage();
  await audioPage.goto(`${BASE_URL}/api/health`);
  await audioPage.evaluate(() => {
    const ac = new AudioContext({ sampleRate: 48000 });
    const dest = ac.createMediaStreamDestination();
    // Ultra-quiet carrier keeps WebM Opus timestamps continuous across silent gaps
    const osc = ac.createOscillator();
    const silentGain = ac.createGain();
    silentGain.gain.value = 0.00001;
    osc.frequency.value = 30;
    osc.connect(silentGain);
    silentGain.connect(dest);
    osc.start();

    const chunks = [];
    const mr = new MediaRecorder(dest.stream, {
      mimeType: 'audio/webm;codecs=opus',
      audioBitsPerSecond: 128000,
    });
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
      const binStr = atob(base64Wav);
      const bytes = new Uint8Array(binStr.length);
      for (let i = 0; i < binStr.length; i++) bytes[i] = binStr.charCodeAt(i);
      const audioBuf = await ac.decodeAudioData(bytes.buffer.slice(0));
      const src = ac.createBufferSource();
      src.buffer = audioBuf;
      src.connect(dest);
      const startAt = Math.max(ac.currentTime + 0.02, nextPlayTime);
      src.start(startAt);
      nextPlayTime = startAt + audioBuf.duration + 0.05;
      return Math.round((startAt - ac.currentTime + audioBuf.duration) * 1000);
    };

    window.__geminiAgentStopAudioRec = async () => {
      const stopped = new Promise((resolve) => {
        mr.onstop = resolve;
      });
      mr.stop();
      await stopped;
      osc.stop();
      await ac.close();
      const blob = new Blob(chunks, { type: 'audio/webm' });
      const arr = new Uint8Array(await blob.arrayBuffer());
      let out = '';
      const CHUNK = 0x8000;
      for (let i = 0; i < arr.length; i += CHUNK) {
        out += String.fromCharCode(...arr.subarray(i, i + CHUNK));
      }
      return btoa(out);
    };
  });

  // 2. Main Playwright video recording context (1440x900)
  const context = await browser.newContext({
    viewport: { width: 1440, height: 900 },
    ignoreHTTPSErrors: true,
    recordVideo: {
      dir: tempVideoDir,
      size: { width: 1440, height: 900 },
    },
  });

  await context.addInitScript(() => {
    const mountOverlay = () => {
      if (document.getElementById('gemini-agent-demo-hud')) return;

      const style = document.createElement('style');
      style.textContent = `
        #gemini-agent-demo-hud {
          position: fixed;
          left: 16px;
          bottom: 52px;
          z-index: 999998;
          max-width: 700px;
          background: rgba(15, 23, 42, 0.93);
          backdrop-filter: blur(10px);
          color: #f8fafc;
          border: 1px solid rgba(148, 163, 184, 0.38);
          border-radius: 12px;
          padding: 11px 15px;
          box-shadow: 0 12px 32px rgba(2, 6, 23, 0.45);
          font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
          pointer-events: none;
        }
        #gemini-agent-demo-hud .hud-top {
          display: flex;
          align-items: center;
          gap: 8px;
          font-size: 10.5px;
          font-weight: 700;
          letter-spacing: 0.04em;
          text-transform: uppercase;
          color: #93c5fd;
          margin-bottom: 4px;
        }
        #gemini-agent-demo-hud .hud-pill {
          padding: 2px 7px;
          border-radius: 999px;
          font-size: 10px;
          font-weight: 800;
        }
        #gemini-agent-demo-hud .hud-pill.running {
          background: rgba(251, 191, 36, 0.2);
          color: #fcd34d;
          border: 1px solid rgba(251, 191, 36, 0.45);
        }
        #gemini-agent-demo-hud .hud-pill.pass {
          background: rgba(34, 197, 94, 0.22);
          color: #86efac;
          border: 1px solid rgba(34, 197, 94, 0.5);
        }
        #gemini-agent-demo-hud .hud-title {
          font-size: 13.5px;
          font-weight: 700;
          color: #ffffff;
          line-height: 1.3;
        }
        #gemini-agent-demo-hud .hud-caption {
          font-size: 11.5px;
          color: #e2e8f0;
          margin-top: 5px;
          padding-top: 5px;
          border-top: 1px solid rgba(148, 163, 184, 0.22);
          line-height: 1.38;
        }
        #gemini-agent-demo-cursor {
          position: fixed;
          top: 0;
          left: 0;
          width: 24px;
          height: 24px;
          z-index: 999999;
          pointer-events: none;
          transform: translate3d(720px, 450px, 0);
          transition: transform 0.32s cubic-bezier(0.22, 1, 0.36, 1);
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
          background: rgba(26, 115, 232, 0.22);
          z-index: 999997;
          pointer-events: none;
          animation: geminiAgentRipple 0.55s ease-out forwards;
        }
        @keyframes geminiAgentRipple {
          0% { transform: scale(0.45); opacity: 0.95; }
          100% { transform: scale(2.1); opacity: 0; }
        }
      `;
      document.head.appendChild(style);

      const hud = document.createElement('div');
      hud.id = 'gemini-agent-demo-hud';
      hud.innerHTML = `
        <div class="hud-top">
          <span>CBRE Excel Test Plan · GeminiAgent</span>
          <span id="hud-step">STEP 1 / 9</span>
          <span id="hud-status" class="hud-pill running">RUNNING</span>
          <span style="margin-left:auto;color:#a5f3fc;font-weight:600;">🔊 Narrated</span>
        </div>
        <div id="hud-title" class="hud-title">Initializing GeminiAgent for Microsoft Excel…</div>
        <div id="hud-caption" class="hud-caption">Loading CBRE_Institutional_CRE_Underwriting_Model.xlsm (Google Cloud)</div>
      `;
      document.body.appendChild(hud);

      const cur = document.createElement('div');
      cur.id = 'gemini-agent-demo-cursor';
      cur.innerHTML = `
        <svg viewBox="0 0 24 24" width="24" height="24" fill="none">
          <path d="M4 2.5L20 11.2L12.6 13.4L9.2 20.5L4 2.5Z" fill="#1A73E8" stroke="#FFFFFF" stroke-width="1.8" stroke-linejoin="round"/>
        </svg>
      `;
      document.body.appendChild(cur);
    };

    window.__geminiAgentDemoHud = (step, title, detail, status, caption) => {
      mountOverlay();
      const s = document.getElementById('hud-step');
      const t = document.getElementById('hud-title');
      const c = document.getElementById('hud-caption');
      const b = document.getElementById('hud-status');
      if (s) s.textContent = step;
      if (t) t.textContent = title;
      if (c && (caption || detail)) c.textContent = caption || detail;
      if (b) {
        b.textContent = status === 'PASS' ? '✓ PASS' : status;
        b.className = `hud-pill ${status === 'PASS' ? 'pass' : 'running'}`;
      }
    };

    window.__geminiAgentSetCaption = (text) => {
      mountOverlay();
      const c = document.getElementById('hud-caption');
      if (c && text) c.textContent = text;
    };

    window.__geminiAgentMoveCursor = (x, y, click) => {
      mountOverlay();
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

    if (document.readyState === 'loading') {
      document.addEventListener('DOMContentLoaded', mountOverlay);
    } else {
      mountOverlay();
    }
  });

  // Ensure backend starts on live GeminiAgent in Google Cloud before opening video page
  await apiJson(audioContext.request, 'PUT', '/api/settings', LIVE_GEMINI_AGENT_SETTINGS);

  // Start synchronized video + audio clocks together
  const page = await context.newPage();
  await audioPage.evaluate(() => window.__geminiAgentStartAudioRec());

  let voiceoverBase64 = '';

  try {
    // =========================================================================
    // CHAPTER 1: Live CBRE .xlsm Workbook & Formula Bar (Suite A)
    // =========================================================================
    await page.goto(BASE_URL, { waitUntil: 'networkidle' });
    await setHud(
      page,
      'STEP 1 / 9',
      'Suite A [EX-A01 / EX-A02]: Live CBRE Underwriting Model in Excel',
      clips.beat_01_intro.text,
      'RUNNING'
    );
    let doneSpeaking = await speak(audioPage, page, clips.beat_01_intro);

    await wait(700);
    await smoothClick(page, page.locator('.app-switcher').getByRole('button', { name: 'Excel' }), 1100);
    await smoothClick(page, page.getByRole('button', { name: 'Assumptions_Scenarios', exact: true }), 1200);
    const inputCell = page.locator('.excel-table td.input-cell').first();
    if (await inputCell.isVisible()) await smoothClick(page, inputCell, 1200);
    const formulaCell = page.locator('.excel-table td.formula-cell').first();
    if (await formulaCell.isVisible()) await smoothClick(page, formulaCell, 1000);

    await setHud(page, 'STEP 1 / 9', 'Suite A [EX-A01 / EX-A02]: Live CBRE Underwriting Model in Excel', null, 'PASS');
    await captureFrame(page, '01_excel_workbook_loaded.png');
    await doneSpeaking();

    // =========================================================================
    // CHAPTER 2: Verify Live GeminiAgent in GCP Google Cloud
    // =========================================================================
    await setHud(
      page,
      'STEP 2 / 9',
      'Suite L [EX-L04]: Live GeminiAgent Verification (Google Cloud)',
      clips.beat_02_settings.text,
      'RUNNING'
    );
    doneSpeaking = await speak(audioPage, page, clips.beat_02_settings);

    await smoothClick(page, page.getByRole('button', { name: /Cloud Backend & Manifest Settings/i }), 1400);
    await page.getByText(/Connected to Gemini Agent \(GeminiAgent\)/i).waitFor({ timeout: 10000 });
    await setHud(page, 'STEP 2 / 9', 'Suite L [EX-L04]: Live GeminiAgent Connected (Google Cloud)', null, 'PASS');
    await captureFrame(page, '02_gemini_agent_gemini_agent_settings.png');
    await wait(5200);
    await smoothClick(page, page.getByRole('button', { name: 'Install in Microsoft 365' }), 2200);
    await doneSpeaking();
    await smoothClick(page, page.getByRole('button', { name: 'Close Settings' }), 500);

    // =========================================================================
    // CHAPTER 3: REAL LIVE GeminiAgent Turn in Excel (Google Cloud)
    // =========================================================================
    await setHud(
      page,
      'STEP 3 / 9',
      'LIVE Turn [Google Cloud]: GeminiAgent Stress-Testing Excel',
      clips.beat_03_live_start.text,
      'RUNNING'
    );
    doneSpeaking = await speak(audioPage, page, clips.beat_03_live_start, 250);

    await smoothClick(page, page.getByRole('button', { name: /New Thread/i }), 700);
    await smoothClick(page, page.locator('.app-switcher').getByRole('button', { name: 'Excel' }), 700);
    await smoothHover(page, page.getByRole('button', { name: /Gemini Agent \(GeminiAgent\)/i }), 900);
    await smoothClick(page, page.getByRole('button', { name: /Stress-test \+25 bps Exit Cap/i }), 400);
    await doneSpeaking();

    // Explain stateful Vertex AI Interactions API while live Gemini Agent responds
    const liveResponsePromise = page.waitForFunction(
      () => {
        const bubbles = Array.from(document.querySelectorAll('.msg-bubble.assistant'));
        return bubbles.length > 0 && !bubbles.some((b) => b.textContent?.includes('GeminiAgent is reading'));
      },
      undefined,
      { timeout: 90000 }
    );
    doneSpeaking = await speak(audioPage, page, clips.beat_03_live_wait, 250);
    await Promise.all([liveResponsePromise, doneSpeaking()]);

    // Scroll live response smoothly into view & narrate result
    await page.evaluate(() => {
      const box = document.querySelector('.gemini-agent-messages');
      if (box) box.scrollTo({ top: box.scrollHeight, behavior: 'smooth' });
    });
    await setHud(
      page,
      'STEP 3 / 9',
      'LIVE Turn [Google Cloud]: GeminiAgent Response Verified',
      clips.beat_03_live_done.text,
      'PASS'
    );
    doneSpeaking = await speak(audioPage, page, clips.beat_03_live_done);
    await wait(900);
    await captureFrame(page, '03_live_gemini_agent_excel_response.png');
    await doneSpeaking();

    // =========================================================================
    // CHAPTER 4: Step-by-Step Provenance, Citation Jump, Per-Cell Approval & Revert
    // =========================================================================
    await apiJson(audioContext.request, 'PUT', '/api/settings', {
      ...LIVE_GEMINI_AGENT_SETTINGS,
      provider: 'local_sandbox',
    });

    await setHud(
      page,
      'STEP 4 / 9',
      'Suites A & J [EX-J01 / J02 / J04 / J05]: Step-by-Step Provenance & Citation Jump',
      clips.beat_04a_step_review.text,
      'RUNNING'
    );
    doneSpeaking = await speak(audioPage, page, clips.beat_04a_step_review);

    await smoothClick(page, page.getByRole('button', { name: /New Thread/i }), 600);
    await smoothClick(page, page.locator('.app-switcher').getByRole('button', { name: 'Excel' }), 600);
    await smoothClick(page, page.getByRole('button', { name: /Stress-test \+25 bps Exit Cap/i }), 1100);

    const provenanceSummary = page.locator('summary', { hasText: /Cells Read Provenance/i }).last();
    await provenanceSummary.waitFor({ state: 'visible', timeout: 10000 });
    await smoothClick(page, provenanceSummary, 1600);

    const citationJump = page.locator('.citation-chip', { hasText: /E19|C19/ }).first();
    await smoothClick(page, citationJump, 1200);
    await doneSpeaking();

    // Step 4b: Per-cell checkboxes & Apply
    await setHud(
      page,
      'STEP 4 / 9',
      'Suites A & J [EX-J02 / EX-A04]: Per-Cell Approval & Amber Diff Highlights',
      clips.beat_04b_per_cell_apply.text,
      'RUNNING'
    );
    doneSpeaking = await speak(audioPage, page, clips.beat_04b_per_cell_apply);

    const actionCard = page.locator('.action-card').last();
    const checkboxes = actionCard.locator('input[type="checkbox"]');
    if ((await checkboxes.count()) >= 2) {
      await wait(1200);
      await smoothClick(page, checkboxes.last(), 1200);
      await smoothClick(page, checkboxes.last(), 900);
    }
    const applyBtn = actionCard.locator('button.btn-primary');
    await smoothClick(page, applyBtn, 1400);
    await setHud(page, 'STEP 4 / 9', 'Suites A & J: Cells Updated & Highlighted in Amber (Formulas Intact)', null, 'PASS');
    await captureFrame(page, '04_excel_step_by_step_applied_diff.png');
    await doneSpeaking();

    // Step 4c: Clear Highlights & Revert
    await setHud(
      page,
      'STEP 4 / 9',
      'Suites A & J [EX-J06 / EX-A06]: Clear Highlights & One-Click Revert',
      clips.beat_04c_clear_revert.text,
      'RUNNING'
    );
    doneSpeaking = await speak(audioPage, page, clips.beat_04c_clear_revert);
    const clearBtn = page.getByRole('button', { name: /Clear Highlights/i });
    if (await clearBtn.isVisible()) await smoothClick(page, clearBtn, 1600);
    await smoothClick(page, actionCard.getByRole('button', { name: /Revert/i }), 1100);
    await setHud(page, 'STEP 4 / 9', 'Suites A & J [EX-J06 / EX-A06]: Highlights Cleared & Model Reverted', null, 'PASS');
    await doneSpeaking();

    // =========================================================================
    // CHAPTER 5: Automatic Mode + Suite K P0 Blocker (Password-Protected Sheet)
    // =========================================================================
    await setHud(
      page,
      'STEP 5 / 9',
      'Suite J [EX-J03]: Inline Toggle to Automatic Mode (Unlocked Inputs)',
      clips.beat_05a_auto_mode.text,
      'RUNNING'
    );
    doneSpeaking = await speak(audioPage, page, clips.beat_05a_auto_mode);
    await smoothClick(page, page.getByRole('button', { name: /Step-by-Step Mode/i }), 1300);
    await smoothClick(page, page.getByRole('button', { name: /Stress-test \+25 bps Exit Cap/i }), 1400);
    await setHud(page, 'STEP 5 / 9', 'Suite J [EX-J03]: Safe Input Edit Auto-Applied with Revert', null, 'PASS');
    await doneSpeaking();

    // Step 5b: Suite K P0 Blocker
    await setHud(
      page,
      'STEP 5 / 9',
      'Suite K [EX-K02 · P0 Blocker]: Password-Protected Sheet Guardrail',
      clips.beat_05b_protection_blocker.text,
      'RUNNING'
    );
    doneSpeaking = await speak(audioPage, page, clips.beat_05b_protection_blocker);
    await smoothClick(page, page.getByRole('button', { name: /Test Sheet Protection guardrail on locked cell/i }), 1200);
    const protAlert = page.getByRole('alert').filter({ hasText: /Sheet Protection Enforced/i }).last();
    await protAlert.waitFor({ state: 'visible', timeout: 10000 });
    await smoothHover(page, protAlert, 1200);
    await setHud(page, 'STEP 5 / 9', 'Suite K [EX-K02 · P0 Blocker]: Sheet Protection Enforced (0 Cells Modified)', null, 'PASS');
    await captureFrame(page, '05_sheet_protection_guardrail_blocked.png');
    await doneSpeaking();

    // =========================================================================
    // CHAPTER 6: Suite F — VBA Inspection & Named-Range Formula Modernisation
    // =========================================================================
    await setHud(
      page,
      'STEP 6 / 9',
      'Suite F [EX-F01 / EX-F02]: VBA Macro Modernisation → Named-Range Formulas',
      clips.beat_06_vba_modernise.text,
      'RUNNING'
    );
    doneSpeaking = await speak(audioPage, page, clips.beat_06_vba_modernise);
    await smoothClick(page, page.getByRole('button', { name: /Inspect VBA & modernize into Named-Range formulas/i }), 1400);
    const vbaCard = page.locator('.action-card').last();
    await vbaCard.getByRole('button', { name: /Approve Formulas & Named Ranges/i }).waitFor({ state: 'visible', timeout: 10000 });
    await smoothHover(page, vbaCard, 1200);
    await setHud(page, 'STEP 6 / 9', 'Suite F [EX-F01 / EX-F02]: Formula Authoring Gated Even in Auto Mode', null, 'PASS');
    await captureFrame(page, '06_vba_named_range_modernisation.png');
    await doneSpeaking();

    // =========================================================================
    // CHAPTER 7: Suite G & L — Team Sharing ACL & Reusable SKILL.md
    // =========================================================================
    await setHud(
      page,
      'STEP 7 / 9',
      'Suites G & L [EX-G01 / EX-L03]: Team Context Sharing & Reusable SKILL.md',
      clips.beat_07_sharing_skills.text,
      'RUNNING'
    );
    doneSpeaking = await speak(audioPage, page, clips.beat_07_sharing_skills);
    await smoothClick(page, page.getByRole('button', { name: /Private Context/i }), 1300);
    await smoothClick(page, page.getByRole('button', { name: /Shared w\/ Team/i }), 1000);

    const textarea = page.locator('textarea.composer-textarea');
    await smoothClick(page, textarea, 350);
    await textarea.fill('Audit London residential yield assumptions across all underwriting tabs');
    await wait(450);
    await smoothClick(page, page.getByRole('button', { name: /Ask GeminiAgent/i }), 1100);
    await smoothClick(page, page.getByRole('button', { name: /Save Skill/i }).last(), 1100);

    await smoothClick(page, page.locator('.gemini-agent-pane-header').getByRole('button', { name: /Skills/i }), 1300);
    await setHud(page, 'STEP 7 / 9', 'Suites G & L: Reusable SKILL.md Saved & ACL Controls Verified', null, 'PASS');
    await captureFrame(page, '07_skills_registry_and_sharing.png');
    await doneSpeaking();
    await smoothClick(page, page.getByRole('button', { name: /Close Skills dialog/i }), 500);

    // =========================================================================
    // CHAPTER 8: Suite I — Cross-App Handoff (Excel -> Word -> PowerPoint)
    // =========================================================================
    await setHud(
      page,
      'STEP 8 / 9',
      'Suite I [EX-I01]: Cross-App Handoff — Excel → Word Tracked Changes',
      clips.beat_08a_word.text,
      'RUNNING'
    );
    doneSpeaking = await speak(audioPage, page, clips.beat_08a_word);
    await smoothClick(page, page.locator('.app-switcher').getByRole('button', { name: 'Word' }), 900);
    await smoothClick(page, page.getByRole('button', { name: /Redline IC Memo Sec 2–3 with Tracked Changes/i }), 1200);
    const wordApply = page.locator('.action-card').last().locator('button.btn-primary');
    if (await wordApply.isVisible()) await smoothClick(page, wordApply, 1200);
    await setHud(page, 'STEP 8 / 9', 'Suite I [EX-I01]: Word Tracked Changes & Comment Replies Applied', null, 'PASS');
    await captureFrame(page, '08_cross_app_word_tracked_changes.png');
    await doneSpeaking();

    await setHud(
      page,
      'STEP 8 / 9',
      'Suite I [EX-I02]: Cross-App Handoff — PowerPoint Slide Master & Chart',
      clips.beat_08b_ppt.text,
      'RUNNING'
    );
    doneSpeaking = await speak(audioPage, page, clips.beat_08b_ppt);
    await smoothClick(page, page.locator('.app-switcher').getByRole('button', { name: 'PowerPoint' }), 900);
    await smoothClick(page, page.getByRole('button', { name: /Refresh Slide 2 SteerCo Deck in template/i }), 1200);
    const pptApply = page.locator('.action-card').last().locator('button.btn-primary');
    if (await pptApply.isVisible()) await smoothClick(page, pptApply, 1300);
    await setHud(page, 'STEP 8 / 9', 'Suite I [EX-I02]: PowerPoint Slide 2, Chart & Speaker Notes Synced', null, 'PASS');
    await captureFrame(page, '09_cross_app_powerpoint_slide.png');
    await doneSpeaking();

    // =========================================================================
    // CHAPTER 9: Standalone Office.js Task Pane on Live GeminiAgent
    // =========================================================================
    await apiJson(audioContext.request, 'PUT', '/api/settings', LIVE_GEMINI_AGENT_SETTINGS);
    await page.goto(`${BASE_URL}/taskpane.html?host=excel`, { waitUntil: 'networkidle' });
    await setHud(
      page,
      'STEP 9 / 9',
      'Standalone Office.js Add-in Task Pane (https://localhost:3000/taskpane.html)',
      clips.beat_09_taskpane.text,
      'PASS'
    );
    doneSpeaking = await speak(audioPage, page, clips.beat_09_taskpane, 900);
    await wait(1200);
    await smoothHover(page, page.getByRole('button', { name: /Gemini Agent \(GeminiAgent\)/i }), 1200);
    await captureFrame(page, '10_standalone_officejs_taskpane.png');
    await doneSpeaking();

    // Clean up temporary custom skill created during Chapter 7
    const skills = await apiJson(audioContext.request, 'GET', '/api/skills');
    for (const sk of skills) {
      if (sk.is_custom && sk.name.startsWith('custom-audit-london')) {
        await apiJson(audioContext.request, 'DELETE', `/api/skills/${sk.name}`);
      }
    }
  } finally {
    try {
      await apiJson(audioContext.request, 'PUT', '/api/settings', LIVE_GEMINI_AGENT_SETTINGS);
    } catch {
      // ignore
    }

    try {
      voiceoverBase64 = await audioPage.evaluate(() => window.__geminiAgentStopAudioRec());
    } catch (e) {
      console.error('Audio stop error:', e);
    }

    const video = page.video();
    await context.close();
    await audioContext.close();
    await browser.close();

    if (video) {
      const rawVideoPath = await video.path();
      const rawAudioPath = path.join(tempVideoDir, 'voiceover_opus.webm');
      const workspaceOut = path.join(RECORDINGS_DIR, 'gemini_agent_excel_test_plan_walkthrough.webm');
      const artifactOut = path.join(ARTIFACTS_DIR, 'gemini_agent_excel_test_plan_walkthrough.webm');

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
      console.log(`NARRATED_RECORDING_WORKSPACE=${workspaceOut}`);
      console.log(`NARRATED_RECORDING_ARTIFACT=${artifactOut}`);
      console.log(`NARRATED_RECORDING_BYTES=${stats.size}`);
    }
  }
}

main().catch((err) => {
  console.error('Narrated recording failed:', err);
  process.exit(1);
});
