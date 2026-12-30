import crypto from 'node:crypto';
import fs from 'node:fs/promises';
import path from 'node:path';
import { createRequire } from 'node:module';

const require = createRequire(import.meta.url);

export const NAUKRI_AUTH_STATES = Object.freeze({
  NOT_CONNECTED: 'Not Connected',
  CONFIG_SAVED: 'Configuration Saved',
  AUTH_PENDING: 'Authentication Pending',
  AUTHENTICATED: 'Authenticated',
  SESSION_EXPIRED: 'Session Expired',
  AUTH_FAILED: 'Authentication Failed',
});

export const NAUKRI_URLS = Object.freeze({
  LOGIN: 'https://www.naukri.com/nlogin/login',
  HOMEPAGE: 'https://www.naukri.com/mnjuser/homepage',
  PROFILE: 'https://www.naukri.com/mnjuser/profile',
  SEARCH_BASE: 'https://www.naukri.com/',
});

const DATA_DIR = path.resolve(process.cwd(), 'data');
const SESSION_ENC_PATH = path.resolve(DATA_DIR, 'naukri-session.enc.json');
const PLAYWRIGHT_CANDIDATES = [
  'playwright-core',
  'playwright',
  '/usr/local/share/bun-global/node_modules/playwright-core',
];
const CHROME_EXEC_CANDIDATES = [
  process.env.PLAYWRIGHT_EXECUTABLE_PATH || '',
  '/ms-playwright/chrome-headless-shell-linux64/chrome-headless-shell',
  '/usr/bin/chromium',
  '/usr/bin/chromium-browser',
  '/usr/bin/google-chrome',
].filter(Boolean);

// Ephemeral fallback key keeps session storage secure even when SESSION_ENCRYPTION_KEY is unset.
const EPHEMERAL_KEY = crypto.randomBytes(32);
let keySource = process.env.SESSION_ENCRYPTION_KEY && process.env.SESSION_ENCRYPTION_KEY.trim().length > 0
  ? 'env'
  : 'ephemeral_memory';

function getEncryptionKey() {
  const raw = process.env.SESSION_ENCRYPTION_KEY;
  if (raw && raw.trim().length > 0) {
    keySource = 'env';
    return crypto.createHash('sha256').update(raw.trim()).digest();
  }
  keySource = 'ephemeral_memory';
  return EPHEMERAL_KEY;
}

export function getEncryptionKeySource() {
  getEncryptionKey();
  return keySource;
}

function isAllowedNaukriHost(hostname) {
  const host = String(hostname || '').toLowerCase();
  return host === 'naukri.com' || host.endsWith('.naukri.com');
}

export function isAllowedNaukriUrl(rawUrl) {
  try {
    const parsed = new URL(String(rawUrl || ''));
    return (parsed.protocol === 'https:' || parsed.protocol === 'http:') && isAllowedNaukriHost(parsed.hostname);
  } catch {
    return false;
  }
}

export function isSafeHttpUrl(rawUrl) {
  try {
    const parsed = new URL(String(rawUrl || ''));
    if (parsed.protocol !== 'https:' && parsed.protocol !== 'http:') return false;
    const host = parsed.hostname.toLowerCase();
    if (
      host === 'localhost' ||
      host === '127.0.0.1' ||
      host === '::1' ||
      host === '0.0.0.0' ||
      host === '169.254.169.254' ||
      host.endsWith('.local') ||
      host.endsWith('.internal') ||
      /^10\./.test(host) ||
      /^192\.168\./.test(host) ||
      /^172\.(1[6-9]|2\d|3[0-1])\./.test(host)
    ) {
      return false;
    }
    return true;
  } catch {
    return false;
  }
}

function loadPlaywright() {
  for (const mod of PLAYWRIGHT_CANDIDATES) {
    try {
      const pw = require(mod);
      if (pw && pw.chromium) return { chromium: pw.chromium, source: mod };
    } catch {
      // try next candidate
    }
  }
  return null;
}

async function resolveChromeExecutable() {
  for (const candidate of CHROME_EXEC_CANDIDATES) {
    try {
      await fs.access(candidate);
      return candidate;
    } catch {
      // try next candidate
    }
  }
  return undefined;
}

export async function getBrowserRuntimeStatus() {
  const pw = loadPlaywright();
  const executablePath = await resolveChromeExecutable();
  return {
    playwrightAvailable: Boolean(pw),
    playwrightSource: pw?.source || '',
    executablePath: executablePath || '',
    displayAvailable: Boolean(process.env.DISPLAY),
    mode: process.env.DISPLAY ? 'interactive_gui' : 'headless_server',
  };
}

/**
 * Parse cookies provided either as JSON array (Playwright / browser extension export)
 * or raw HTTP `Cookie:` header string. Strictly allowlists *.naukri.com cookies only.
 */
export function parseAuthorizedCookies(input) {
  const nowSec = Math.floor(Date.now() / 1000);
  const cookies = [];

  if (Array.isArray(input)) {
    for (const c of input) {
      if (!c || typeof c !== 'object') continue;
      const name = String(c.name || '').trim();
      const value = String(c.value ?? '').trim();
      const rawDomain = String(c.domain || '.naukri.com').trim().replace(/^\./, '');
      if (!name || !value) continue;
      if (!isAllowedNaukriHost(rawDomain)) continue;
      const rawExp = Number(c.expirationDate ?? c.expires ?? 0);
      const expires = Number.isFinite(rawExp) && rawExp > 0 ? Math.floor(rawExp) : -1;
      cookies.push({
        name: name.slice(0, 120),
        value: value.slice(0, 4096),
        domain: c.domain && String(c.domain).startsWith('.') ? `.${rawDomain}` : `.${rawDomain}`,
        path: typeof c.path === 'string' && c.path.startsWith('/') ? c.path.slice(0, 120) : '/',
        httpOnly: Boolean(c.httpOnly),
        secure: c.secure !== false,
        sameSite: ['Strict', 'Lax', 'None'].includes(c.sameSite) ? c.sameSite : 'Lax',
        expires,
      });
    }
  } else if (typeof input === 'string') {
    const trimmed = input.trim();
    if (!trimmed) return { ok: false, error: 'Paste exported Naukri cookies (JSON array or Cookie header string).' };
    if (trimmed.startsWith('[') || trimmed.startsWith('{')) {
      try {
        const parsed = JSON.parse(trimmed);
        const list = Array.isArray(parsed) ? parsed : (Array.isArray(parsed?.cookies) ? parsed.cookies : null);
        if (!list) return { ok: false, error: 'JSON must be an array of cookies or an object containing a "cookies" array.' };
        return parseAuthorizedCookies(list);
      } catch {
        return { ok: false, error: 'Invalid JSON cookie export.' };
      }
    }
    // Parse standard `Cookie: k=v; k2=v2` header string
    const header = trimmed.replace(/^cookie:\s*/i, '');
    const parts = header.split(';');
    for (const part of parts) {
      const idx = part.indexOf('=');
      if (idx <= 0) continue;
      const name = part.slice(0, idx).trim();
      const value = part.slice(idx + 1).trim();
      if (!name || !value) continue;
      if (/^(password|pass|pwd)$/i.test(name)) continue;
      cookies.push({
        name: name.slice(0, 120),
        value: value.slice(0, 4096),
        domain: '.naukri.com',
        path: '/',
        httpOnly: false,
        secure: true,
        sameSite: 'Lax',
        expires: -1,
      });
    }
  } else {
    return { ok: false, error: 'Invalid session payload.' };
  }

  if (cookies.length === 0) {
    return { ok: false, error: 'No valid *.naukri.com session cookies were found in your input.' };
  }

  // Deduplicate by name
  const byName = new Map();
  for (const c of cookies) byName.set(c.name, c);
  const unique = Array.from(byName.values());

  const knownAuthNames = ['nauk_at', 'nauk_rt', 'NKWAP', 'MYNAUKRI', 'nauk_sid', 't_id', '_t_ds'];
  const authCookiesFound = unique.filter((c) => knownAuthNames.some((k) => c.name.toLowerCase() === k.toLowerCase())).map((c) => c.name);
  const withExpiry = unique.filter((c) => c.expires > 0);
  const expiredCookies = withExpiry.filter((c) => c.expires <= nowSec);
  const allExpired = withExpiry.length > 0 && expiredCookies.length === withExpiry.length;
  const authExpired = expiredCookies.some((c) => knownAuthNames.some((k) => c.name.toLowerCase() === k.toLowerCase()));

  const fingerprint = crypto
    .createHash('sha256')
    .update(unique.map((c) => `${c.name}:${c.value}`).sort().join('|'))
    .digest('hex')
    .slice(0, 12);

  return {
    ok: true,
    cookies: unique,
    metadata: {
      cookieCount: unique.length,
      cookieNames: unique.map((c) => c.name).slice(0, 20),
      authCookiesFound,
      hasAuthTokenCookie: authCookiesFound.length > 0,
      sessionFingerprint: fingerprint,
      expiredCount: expiredCookies.length,
      anyAuthExpired: authExpired,
      allExpired,
      earliestExpiry: withExpiry.length ? new Date(Math.min(...withExpiry.map((c) => c.expires)) * 1000).toISOString() : null,
      latestExpiry: withExpiry.length ? new Date(Math.max(...withExpiry.map((c) => c.expires)) * 1000).toISOString() : null,
    },
  };
}

export async function saveEncryptedNaukriSession(cookies, metadata = {}) {
  await fs.mkdir(DATA_DIR, { recursive: true });
  const key = getEncryptionKey();
  const iv = crypto.randomBytes(12);
  const cipher = crypto.createCipheriv('aes-256-gcm', key, iv);
  const plaintext = JSON.stringify({
    savedAt: new Date().toISOString(),
    cookies,
    metadata,
  });
  const ciphertext = Buffer.concat([cipher.update(plaintext, 'utf8'), cipher.final()]);
  const authTag = cipher.getAuthTag();

  const envelope = {
    version: 1,
    algorithm: 'aes-256-gcm',
    keySource,
    iv: iv.toString('base64'),
    authTag: authTag.toString('base64'),
    ciphertext: ciphertext.toString('base64'),
    savedAt: new Date().toISOString(),
    metadata: {
      cookieCount: metadata.cookieCount || cookies.length,
      authCookiesFound: metadata.authCookiesFound || [],
      hasAuthTokenCookie: Boolean(metadata.hasAuthTokenCookie),
      sessionFingerprint: metadata.sessionFingerprint || '',
      earliestExpiry: metadata.earliestExpiry || null,
      latestExpiry: metadata.latestExpiry || null,
    },
  };
  await fs.writeFile(SESSION_ENC_PATH, JSON.stringify(envelope, null, 2), { mode: 0o600 });
  return envelope.metadata;
}

export async function loadEncryptedNaukriSession() {
  try {
    const raw = await fs.readFile(SESSION_ENC_PATH, 'utf8');
    const env = JSON.parse(raw);
    if (!env || env.algorithm !== 'aes-256-gcm' || !env.iv || !env.authTag || !env.ciphertext) {
      return { exists: false, reason: 'No valid encrypted session file.' };
    }
    const key = getEncryptionKey();
    const decipher = crypto.createDecipheriv('aes-256-gcm', key, Buffer.from(env.iv, 'base64'));
    decipher.setAuthTag(Buffer.from(env.authTag, 'base64'));
    const dec = Buffer.concat([
      decipher.update(Buffer.from(env.ciphertext, 'base64')),
      decipher.final(),
    ]).toString('utf8');
    const parsed = JSON.parse(dec);
    return {
      exists: true,
      cookies: Array.isArray(parsed.cookies) ? parsed.cookies : [],
      metadata: parsed.metadata || env.metadata || {},
      savedAt: parsed.savedAt || env.savedAt || null,
    };
  } catch (err) {
    if (err?.code === 'ENOENT') {
      return { exists: false, reason: 'No authorized session stored yet.' };
    }
    return {
      exists: true,
      corrupted: true,
      reason: 'Stored session could not be decrypted (server restarted with a new ephemeral key or file changed). Please re-authenticate.',
    };
  }
}

export async function clearEncryptedNaukriSession() {
  try {
    await fs.unlink(SESSION_ENC_PATH);
    return true;
  } catch {
    return false;
  }
}

export async function getNaukriSessionMetadata() {
  try {
    const raw = await fs.readFile(SESSION_ENC_PATH, 'utf8');
    const env = JSON.parse(raw);
    return {
      hasStoredSession: true,
      keySource: env.keySource || 'unknown',
      savedAt: env.savedAt || null,
      cookieCount: env.metadata?.cookieCount || 0,
      authCookiesFound: env.metadata?.authCookiesFound || [],
      hasAuthTokenCookie: Boolean(env.metadata?.hasAuthTokenCookie),
      sessionFingerprint: env.metadata?.sessionFingerprint || '',
      earliestExpiry: env.metadata?.earliestExpiry || null,
      latestExpiry: env.metadata?.latestExpiry || null,
    };
  } catch {
    return {
      hasStoredSession: false,
      keySource: getEncryptionKeySource(),
      savedAt: null,
      cookieCount: 0,
      authCookiesFound: [],
      hasAuthTokenCookie: false,
      sessionFingerprint: '',
      earliestExpiry: null,
      latestExpiry: null,
    };
  }
}

function detectAkamaiOrBlock(httpStatus, title = '', bodyText = '') {
  const combined = `${title}\n${bodyText}`;
  const refMatch = combined.match(/Reference\s*#[0-9a-f.]+/i);
  const isAkamai = httpStatus === 403 && (/access denied/i.test(combined) || /edgesuite\.net/i.test(combined));
  const isCaptcha = /captcha|verify you are human|are you a robot|recaptcha|hcaptcha|cloudflare/i.test(combined);
  const isOtp = /\benter otp\b|\bone[- ]time password\b|\bverify otp\b/i.test(combined);
  return {
    blocked: isAkamai || httpStatus === 403 || httpStatus === 429,
    blockProvider: isAkamai ? 'Akamai EdgeSuite WAF' : (httpStatus === 429 ? 'Rate Limit (HTTP 429)' : ''),
    blockRef: refMatch ? refMatch[0] : '',
    captchaDetected: isCaptcha,
    otpDetected: isOtp,
  };
}

/**
 * Genuine Playwright verification against Naukri.
 * Never fabricates Authenticated state; explicitly reports Akamai 403 blocks,
 * expired sessions, CAPTCHA/OTP challenges, or network errors.
 */
export async function verifyNaukriSession({ targetUrl = NAUKRI_URLS.HOMEPAGE, hasConfig = false } = {}) {
  const startedAt = Date.now();
  const safeTarget = isAllowedNaukriUrl(targetUrl) ? targetUrl : NAUKRI_URLS.HOMEPAGE;
  const steps = [];
  const runtime = await getBrowserRuntimeStatus();
  const session = await loadEncryptedNaukriSession();

  steps.push({
    step: 'Check runtime & encrypted session',
    ok: runtime.playwrightAvailable,
    detail: runtime.playwrightAvailable
      ? `Playwright available (${runtime.mode}); ${session.exists ? (session.corrupted ? 'session unreadable' : `${session.cookies.length} encrypted cookie(s) loaded`) : 'no session cookies imported yet'}.`
      : 'Playwright browser engine not available on server.',
  });

  if (session.corrupted) {
    return {
      ok: false,
      authState: NAUKRI_AUTH_STATES.SESSION_EXPIRED,
      automationBlocked: false,
      httpStatus: 0,
      latencyMs: Date.now() - startedAt,
      checkedAt: new Date().toISOString(),
      message: session.reason,
      steps: [...steps, { step: 'Decrypt session', ok: false, detail: session.reason }],
    };
  }

  // Check expiration timestamps before making any outbound call
  if (session.exists && session.cookies.length > 0) {
    const nowSec = Math.floor(Date.now() / 1000);
    const expiring = session.cookies.filter((c) => c.expires > 0);
    const knownAuthNames = ['nauk_at', 'nauk_rt', 'nkwap', 'mynaukri', 'nauk_sid'];
    const authExpired = expiring.filter((c) => knownAuthNames.includes(c.name.toLowerCase()) && c.expires <= nowSec);
    const allExpired = expiring.length > 0 && expiring.every((c) => c.expires <= nowSec);
    if (authExpired.length > 0 || allExpired) {
      const expiredMsg = authExpired.length > 0
        ? `Naukri auth cookie (${authExpired.map((c) => c.name).join(', ')}) expired. Automation stopped; please re-authenticate.`
        : 'All stored Naukri session cookies have expired. Please log in again.';
      return {
        ok: false,
        authState: NAUKRI_AUTH_STATES.SESSION_EXPIRED,
        automationBlocked: false,
        httpStatus: 0,
        latencyMs: Date.now() - startedAt,
        checkedAt: new Date().toISOString(),
        message: expiredMsg,
        steps: [...steps, { step: 'Cookie expiration check', ok: false, detail: expiredMsg }],
      };
    }
    steps.push({
      step: 'Cookie expiration check',
      ok: true,
      detail: expiring.length > 0 ? 'Stored cookies have valid future expiry timestamps.' : 'Session cookies present (no expiry timestamp set).',
    });
  }

  if (!runtime.playwrightAvailable) {
    return {
      ok: false,
      authState: hasConfig ? NAUKRI_AUTH_STATES.AUTH_FAILED : NAUKRI_AUTH_STATES.NOT_CONNECTED,
      automationBlocked: false,
      httpStatus: 0,
      latencyMs: Date.now() - startedAt,
      checkedAt: new Date().toISOString(),
      message: 'Browser verification engine unavailable on this server. Use your logged-in browser for manual login and applications.',
      steps,
    };
  }

  const pw = loadPlaywright();
  const launchUrl = session.exists && session.cookies.length > 0 ? safeTarget : NAUKRI_URLS.LOGIN;
  let browser;
  try {
    browser = await pw.chromium.launch({
      executablePath: runtime.executablePath || undefined,
      headless: true,
      args: ['--no-sandbox', '--disable-setuid-sandbox', '--disable-dev-shm-usage'],
    });
    const context = await browser.newContext({
      userAgent: 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36',
      viewport: { width: 1280, height: 800 },
    });

    if (session.exists && session.cookies.length > 0) {
      await context.addCookies(session.cookies.map((c) => ({
        name: c.name,
        value: c.value,
        domain: c.domain || '.naukri.com',
        path: c.path || '/',
        httpOnly: Boolean(c.httpOnly),
        secure: c.secure !== false,
        sameSite: ['Strict', 'Lax', 'None'].includes(c.sameSite) ? c.sameSite : 'Lax',
        expires: c.expires > 0 ? c.expires : -1,
      })));
    }

    const page = await context.newPage();
    const resp = await page.goto(launchUrl, { waitUntil: 'domcontentloaded', timeout: 15000 });
    const httpStatus = resp?.status() || 0;
    const finalUrl = page.url();
    const title = await page.title().catch(() => '');
    const bodyText = await page.evaluate(() => (document.body?.innerText || '').slice(0, 2500)).catch(() => '');
    const hasPasswordInput = await page.locator('input[type="password"]').count().catch(() => 0) > 0;
    const hasLogoutLink = await page.evaluate(() => {
      const text = (document.body?.innerText || '').toLowerCase();
      return text.includes('logout') || text.includes('view & update profile') || text.includes('complete profile');
    }).catch(() => false);

    steps.push({
      step: 'Live Naukri browser probe',
      ok: httpStatus >= 200 && httpStatus < 400,
      detail: `GET ${launchUrl} -> HTTP ${httpStatus} · "${title || 'Untitled'}" (${Date.now() - startedAt}ms)`,
    });

    const block = detectAkamaiOrBlock(httpStatus, title, bodyText);
    if (block.blocked) {
      const refNote = block.blockRef ? ` (${block.blockRef})` : '';
      const msg = block.blockProvider
        ? `Naukri blocked automated server access via ${block.blockProvider}${refNote} — HTTP ${httpStatus} "${title}". This cloud server cannot open or automate Naukri directly. Log in manually in your own browser (or run the Local Browser Helper) and use the manual application workflow.`
        : `Naukri returned HTTP ${httpStatus} "${title}". Automated verification is blocked from this server IP. Use your own browser to log in and apply manually.`;
      steps.push({ step: 'Anti-bot / WAF check', ok: false, detail: msg });
      return {
        ok: false,
        authState: NAUKRI_AUTH_STATES.AUTH_FAILED,
        automationBlocked: true,
        blockProvider: block.blockProvider,
        blockRef: block.blockRef,
        httpStatus,
        finalUrl,
        title,
        latencyMs: Date.now() - startedAt,
        checkedAt: new Date().toISOString(),
        message: msg,
        steps,
      };
    }

    if (block.captchaDetected || block.otpDetected) {
      const challenge = block.otpDetected ? 'OTP verification' : 'CAPTCHA challenge';
      const msg = `Naukri requested ${challenge}. Complete it manually in your browser — AI JobApply never bypasses OTP or CAPTCHA.`;
      steps.push({ step: 'Challenge detection', ok: false, detail: msg });
      return {
        ok: false,
        authState: NAUKRI_AUTH_STATES.AUTH_PENDING,
        automationBlocked: false,
        manualInterventionRequired: true,
        httpStatus,
        finalUrl,
        title,
        latencyMs: Date.now() - startedAt,
        checkedAt: new Date().toISOString(),
        message: msg,
        steps,
      };
    }

    const redirectedToLogin = /\/nlogin\/login/i.test(finalUrl) || hasPasswordInput;
    if (!session.exists || session.cookies.length === 0) {
      const msg = redirectedToLogin
        ? 'Naukri login page is reachable, but no authorized browser session cookies have been imported yet. Log in manually in your browser (completing OTP/CAPTCHA) to authenticate.'
        : 'Naukri responded without an authenticated session. Please complete manual browser login first.';
      steps.push({ step: 'Session check', ok: false, detail: msg });
      return {
        ok: false,
        authState: hasConfig ? NAUKRI_AUTH_STATES.CONFIG_SAVED : NAUKRI_AUTH_STATES.NOT_CONNECTED,
        automationBlocked: false,
        httpStatus,
        finalUrl,
        title,
        latencyMs: Date.now() - startedAt,
        checkedAt: new Date().toISOString(),
        message: msg,
        steps,
      };
    }

    if (redirectedToLogin) {
      const msg = 'Naukri redirected to the login page — your saved session has expired or was signed out. Automation stopped; please re-authenticate.';
      steps.push({ step: 'Session check', ok: false, detail: msg });
      return {
        ok: false,
        authState: NAUKRI_AUTH_STATES.SESSION_EXPIRED,
        automationBlocked: false,
        httpStatus,
        finalUrl,
        title,
        latencyMs: Date.now() - startedAt,
        checkedAt: new Date().toISOString(),
        message: msg,
        steps,
      };
    }

    if (httpStatus >= 200 && httpStatus < 300 && /mnjuser/i.test(finalUrl) && hasLogoutLink) {
      const msg = `Naukri session genuinely verified on ${finalUrl} (HTTP ${httpStatus}, profile/logout controls detected).`;
      steps.push({ step: 'Session check', ok: true, detail: msg });
      return {
        ok: true,
        authState: NAUKRI_AUTH_STATES.AUTHENTICATED,
        automationBlocked: false,
        httpStatus,
        finalUrl,
        title,
        latencyMs: Date.now() - startedAt,
        checkedAt: new Date().toISOString(),
        message: msg,
        steps,
      };
    }

    const msg = `Could not confirm authenticated Naukri homepage (HTTP ${httpStatus}, URL: ${finalUrl}). Session not marked Authenticated.`;
    steps.push({ step: 'Session check', ok: false, detail: msg });
    return {
      ok: false,
      authState: NAUKRI_AUTH_STATES.AUTH_FAILED,
      automationBlocked: false,
      httpStatus,
      finalUrl,
      title,
      latencyMs: Date.now() - startedAt,
      checkedAt: new Date().toISOString(),
      message: msg,
      steps,
    };
  } catch (err) {
    const msg = `Naukri verification probe failed: ${err?.message || 'connection error'}`;
    steps.push({ step: 'Live Naukri browser probe', ok: false, detail: msg });
    return {
      ok: false,
      authState: NAUKRI_AUTH_STATES.AUTH_FAILED,
      automationBlocked: false,
      httpStatus: 0,
      latencyMs: Date.now() - startedAt,
      checkedAt: new Date().toISOString(),
      message: msg,
      steps,
    };
  } finally {
    if (browser) await browser.close().catch(() => {});
  }
}

/**
 * Evaluate candidate eligibility honestly against the real parsed resume & preferences.
 */
export function evaluateJobEligibility(job, { profile = {}, preferences = {} } = {}) {
  const roleText = `${job.role || ''} ${job.description || ''}`.toLowerCase();
  const companyText = String(job.company || '').toLowerCase();
  const locText = `${job.location || ''} ${job.workMode || ''}`.toLowerCase();
  const jobSkills = Array.isArray(job.skills) ? job.skills.map((s) => String(s).trim()).filter(Boolean) : [];
  const profileSkills = Array.isArray(profile.skills) ? profile.skills.map((s) => String(s).trim()).filter(Boolean) : [];
  const prefSkills = String(preferences.skills || '').split(/[,;|]+/).map((s) => s.trim()).filter(Boolean);
  const candidateSkills = Array.from(new Set([...profileSkills, ...prefSkills]));

  const reasons = [];
  let hardBlock = false;

  const excludedCos = String(preferences.excludeCompanies || '').split(/[,;|]+/).map((s) => s.trim().toLowerCase()).filter(Boolean);
  if (excludedCos.some((c) => c && companyText.includes(c))) {
    hardBlock = true;
    reasons.push('Excluded company in your preferences');
  }
  const excludedKws = String(preferences.excludeKeywords || '').split(/[,;|]+/).map((s) => s.trim().toLowerCase()).filter(Boolean);
  const hitExcludedKw = excludedKws.find((k) => k && roleText.includes(k));
  if (hitExcludedKw) {
    hardBlock = true;
    reasons.push(`Excluded keyword matched: "${hitExcludedKw}"`);
  }
  if (preferences.remoteOnly && String(job.workMode || '').toLowerCase() !== 'remote' && !/remote/i.test(locText)) {
    reasons.push('Job does not appear to be Remote (your preference is Remote-only)');
  }

  const matchedSkills = candidateSkills.filter((sk) => {
    const low = sk.toLowerCase();
    return low.length >= 2 && (roleText.includes(low) || jobSkills.some((js) => js.toLowerCase().includes(low)));
  });
  const missingSkills = jobSkills.filter((js) => {
    const low = js.toLowerCase();
    return !candidateSkills.some((cs) => cs.toLowerCase() === low || low.includes(cs.toLowerCase()));
  }).slice(0, 6);

  const hasResume = Boolean(profile.rawText || profileSkills.length > 0);
  if (!hasResume) {
    reasons.push('No resume uploaded yet — upload a resume for full skill eligibility matching');
  } else if (matchedSkills.length > 0) {
    reasons.push(`Matched ${matchedSkills.length} skill(s): ${matchedSkills.slice(0, 5).join(', ')}`);
  } else {
    reasons.push('Limited direct skill overlap detected with current resume');
  }

  const eligible = !hardBlock;
  return {
    eligible,
    hasResume,
    matchedSkills: matchedSkills.slice(0, 10),
    missingSkills,
    reasons,
    summary: !eligible
      ? `Blocked: ${reasons[0]}`
      : hasResume
        ? `${matchedSkills.length} skill match(es) · ${missingSkills.length} gap(s)`
        : 'Resume missing (manual review recommended)',
  };
}

/**
 * Inspect whether a job listing URL is still live and accepting applications.
 * Uses Playwright for Naukri URLs (to detect Akamai 403 honestly) and safe HTTP check for others.
 */
export async function checkJobAcceptingApplications(jobUrl) {
  const safeUrl = String(jobUrl || '').trim();
  if (!isSafeHttpUrl(safeUrl)) {
    return { accepting: false, checked: false, status: 0, error: 'Invalid or disallowed job URL.' };
  }

  if (isAllowedNaukriUrl(safeUrl)) {
    const runtime = await getBrowserRuntimeStatus();
    if (!runtime.playwrightAvailable) {
      return { accepting: null, checked: false, status: 0, automationBlocked: false, error: 'Browser check unavailable on server.' };
    }
    const pw = loadPlaywright();
    let browser;
    try {
      const session = await loadEncryptedNaukriSession();
      browser = await pw.chromium.launch({
        executablePath: runtime.executablePath || undefined,
        headless: true,
        args: ['--no-sandbox', '--disable-setuid-sandbox', '--disable-dev-shm-usage'],
      });
      const context = await browser.newContext({
        userAgent: 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36',
      });
      if (session.exists && !session.corrupted && session.cookies.length > 0) {
        await context.addCookies(session.cookies.map((c) => ({
          name: c.name, value: c.value, domain: c.domain || '.naukri.com', path: c.path || '/',
          httpOnly: Boolean(c.httpOnly), secure: c.secure !== false, sameSite: 'Lax', expires: c.expires > 0 ? c.expires : -1,
        })));
      }
      const page = await context.newPage();
      const resp = await page.goto(safeUrl, { waitUntil: 'domcontentloaded', timeout: 12000 });
      const status = resp?.status() || 0;
      const title = await page.title().catch(() => '');
      const text = await page.evaluate(() => (document.body?.innerText || '').slice(0, 3000)).catch(() => '');
      const block = detectAkamaiOrBlock(status, title, text);
      if (block.blocked) {
        return {
          accepting: null,
          checked: true,
          status,
          automationBlocked: true,
          blockProvider: block.blockProvider,
          blockRef: block.blockRef,
          error: `Naukri blocked automated check (${block.blockProvider || `HTTP ${status}`}${block.blockRef ? ` ${block.blockRef}` : ''}). Open the listing in your browser to verify & apply manually.`,
        };
      }
      if (status === 404 || status === 410 || /job.*expired|no longer accepting|position.*closed|job.*not found/i.test(text)) {
        return { accepting: false, checked: true, status, error: 'Job appears closed or expired.' };
      }
      return { accepting: status >= 200 && status < 400, checked: true, status, automationBlocked: false };
    } catch (err) {
      return { accepting: null, checked: true, status: 0, error: err?.message || 'Job check timed out.' };
    } finally {
      if (browser) await browser.close().catch(() => {});
    }
  }

  // Non-Naukri public HTTP reachability check
  try {
    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), 8000);
    const resp = await fetch(safeUrl, {
      method: 'GET',
      redirect: 'follow',
      signal: controller.signal,
      headers: { 'User-Agent': 'Mozilla/5.0 (compatible; AIJobApply/1.0)' },
    });
    clearTimeout(timer);
    if (resp.status === 404 || resp.status === 410) {
      return { accepting: false, checked: true, status: resp.status, error: `HTTP ${resp.status} — listing no longer available.` };
    }
    const text = (await resp.text().catch(() => '')).slice(0, 6000);
    if (/no longer accepting applications|this job has expired|role has been filled|job not found/i.test(text)) {
      return { accepting: false, checked: true, status: resp.status, error: 'Page indicates the job is no longer accepting applications.' };
    }
    return {
      accepting: resp.status >= 200 && resp.status < 400,
      checked: true,
      status: resp.status,
      error: resp.status >= 400 ? `HTTP ${resp.status}` : '',
    };
  } catch (err) {
    return { accepting: false, checked: true, status: 0, error: err?.message || 'URL unreachable.' };
  }
}

/**
 * Generates an auditable local Playwright helper script the user can run on their own
 * desktop/laptop so login, OTP, and CAPTCHA happen inside a real visible browser on
 * their own IP (where Naukri does not block access with Akamai cloud WAF).
 */
export function generateLocalNaukriHelperScript() {
  return `// Local Naukri Authorized Login Helper (AI JobApply)
// Run on your own computer where you have a real display & residential IP:
//   npm install playwright
//   npx playwright install chromium
//   node naukri-login-helper.mjs
//
// Security:
// - You type your password, OTP, and CAPTCHA directly in Naukri's real window.
// - This script NEVER reads or prints your password.
// - It ONLY prints *.naukri.com session cookies once login succeeds, which you
//   can optionally paste into AI JobApply -> Job Portals -> Naukri -> Import Session.

import { chromium } from 'playwright';

const LOGIN_URL = 'https://www.naukri.com/nlogin/login';
const HOME_URL = 'https://www.naukri.com/mnjuser/homepage';

const browser = await chromium.launch({ headless: false });
const context = await browser.newContext();
const page = await context.newPage();

console.log('Opening Naukri login page in a real browser window...');
await page.goto(LOGIN_URL, { waitUntil: 'domcontentloaded' });
console.log('Please log in manually and complete any OTP or CAPTCHA verification.');
console.log('Waiting up to 5 minutes for authenticated redirect to mnjuser/homepage...');

try {
  await page.waitForURL((u) => u.hostname.endsWith('naukri.com') && u.pathname.includes('/mnjuser/'), {
    timeout: 5 * 60 * 1000,
  });
  await page.goto(HOME_URL, { waitUntil: 'domcontentloaded' });
  const cookies = (await context.cookies()).filter((c) => c.domain.endsWith('naukri.com'));
  console.log('\\n=== AUTHENTICATED NAUKRI SESSION DETECTED ===');
  console.log('Copy the JSON below into AI JobApply -> Job Portals -> Naukri -> Import Authorized Session:');
  console.log(JSON.stringify(cookies, null, 2));
} catch (err) {
  console.error('Login was not completed within the timeout:', err.message);
} finally {
  await browser.close();
}
`;
}

/**
 * Attempt a real Naukri job search ONLY when authorized session exists.
 * Never fabricates listings if unauthenticated or blocked by Akamai.
 */
export async function searchNaukriJobsReal({ keywords = '', location = '' } = {}) {
  const verification = await verifyNaukriSession({ targetUrl: NAUKRI_URLS.HOMEPAGE, hasConfig: true });
  if (!verification.ok) {
    return {
      ok: false,
      authState: verification.authState,
      automationBlocked: Boolean(verification.automationBlocked),
      blockRef: verification.blockRef || '',
      error: verification.message,
      jobs: [],
    };
  }
  const kwSlug = String(keywords || 'software engineer').trim().toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '') || 'jobs';
  const locSlug = String(location || '').trim().toLowerCase().replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');
  const searchUrl = locSlug
    ? `https://www.naukri.com/${kwSlug}-jobs-in-${locSlug}`
    : `https://www.naukri.com/${kwSlug}-jobs`;

  const runtime = await getBrowserRuntimeStatus();
  const pw = loadPlaywright();
  const session = await loadEncryptedNaukriSession();
  let browser;
  try {
    browser = await pw.chromium.launch({
      executablePath: runtime.executablePath || undefined,
      headless: true,
      args: ['--no-sandbox', '--disable-setuid-sandbox', '--disable-dev-shm-usage'],
    });
    const context = await browser.newContext({
      userAgent: 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36',
    });
    await context.addCookies(session.cookies);
    const page = await context.newPage();
    const resp = await page.goto(searchUrl, { waitUntil: 'networkidle', timeout: 18000 });
    const status = resp?.status() || 0;
    const title = await page.title().catch(() => '');
    const bodyText = await page.evaluate(() => (document.body?.innerText || '').slice(0, 2000)).catch(() => '');
    const block = detectAkamaiOrBlock(status, title, bodyText);
    if (block.blocked) {
      return {
        ok: false,
        authState: NAUKRI_AUTH_STATES.AUTH_FAILED,
        automationBlocked: true,
        blockRef: block.blockRef,
        error: `Naukri blocked automated job search (${block.blockProvider}${block.blockRef ? ` ${block.blockRef}` : ''}).`,
        jobs: [],
      };
    }
    const jobs = await page.evaluate(() => {
      const cards = Array.from(document.querySelectorAll('article.jobTuple, div.srp-jobtuple-wrapper'));
      return cards.slice(0, 20).map((card) => {
        const titleEl = card.querySelector('a.title');
        const compEl = card.querySelector('a.comp-name, a.subTitle');
        const locEl = card.querySelector('.locWdth, .location');
        const salEl = card.querySelector('.sal-wrap, .salary');
        const expEl = card.querySelector('.expwdth, .experience');
        return {
          role: titleEl?.textContent?.trim() || '',
          url: titleEl?.getAttribute('href') || '',
          company: compEl?.textContent?.trim() || '',
          location: locEl?.textContent?.trim() || 'India',
          salary: salEl?.textContent?.trim() || 'Not disclosed',
          experience: expEl?.textContent?.trim() || 'Not specified',
        };
      }).filter((j) => j.role && j.company && /^https?:\/\//.test(j.url));
    });
    return {
      ok: true,
      authState: NAUKRI_AUTH_STATES.AUTHENTICATED,
      searchUrl,
      jobs,
    };
  } catch (err) {
    return {
      ok: false,
      authState: NAUKRI_AUTH_STATES.AUTH_FAILED,
      error: err?.message || 'Naukri job search failed.',
      jobs: [],
    };
  } finally {
    if (browser) await browser.close().catch(() => {});
  }
}
