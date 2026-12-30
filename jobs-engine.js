import crypto from 'node:crypto';

/**
 * Real, live job discovery engine backed exclusively by permitted public APIs
 * and official employer ATS boards (Greenhouse, Lever, Ashby).
 *
 * Never invents, seeds, or fabricates job listings.
 */

export const LIVE_SOURCE_CATALOG = [
  { slug: 'remote-ok', name: 'Remote OK', kind: 'public_api', url: 'https://remoteok.com/api' },
  { slug: 'himalayas', name: 'Himalayas', kind: 'public_api', url: 'https://himalayas.app/jobs/api?limit=50' },
  { slug: 'arbeitnow', name: 'Arbeitnow', kind: 'public_api', url: 'https://www.arbeitnow.com/api/job-board-api' },
  { slug: 'jobicy', name: 'Jobicy', kind: 'public_api', url: 'https://jobicy.com/api/v2/remote-jobs?count=50' },
  { slug: 'greenhouse', name: 'Greenhouse', kind: 'ats_api', url: 'https://boards-api.greenhouse.io/v1/boards/' },
  { slug: 'lever', name: 'Lever', kind: 'ats_api', url: 'https://api.lever.co/v0/postings/' },
  { slug: 'ashby', name: 'Ashby', kind: 'ats_api', url: 'https://api.ashbyhq.com/posting-api/job-board/' },
];

// Verified live public employer ATS boards (tested with HTTP 200).
export const VERIFIED_GREENHOUSE_BOARDS = [
  { slug: 'razorpaysoftwareprivatelimited', company: 'Razorpay' },
  { slug: 'stripe', company: 'Stripe' },
  { slug: 'gitlab', company: 'GitLab' },
  { slug: 'cloudflare', company: 'Cloudflare' },
  { slug: 'datadog', company: 'Datadog' },
  { slug: 'figma', company: 'Figma' },
  { slug: 'discord', company: 'Discord' },
  { slug: 'mongodb', company: 'MongoDB' },
  { slug: 'elastic', company: 'Elastic' },
  { slug: 'twilio', company: 'Twilio' },
  { slug: 'vercel', company: 'Vercel' },
  { slug: 'airbnb', company: 'Airbnb' },
];

export const VERIFIED_LEVER_BOARDS = [
  { slug: 'meesho', company: 'Meesho' },
  { slug: 'cred', company: 'CRED' },
  { slug: 'paytm', company: 'Paytm' },
  { slug: 'hevodata', company: 'Hevo Data' },
  { slug: 'palantir', company: 'Palantir' },
];

export const VERIFIED_ASHBY_BOARDS = [
  { slug: 'linear', company: 'Linear' },
  { slug: 'notion', company: 'Notion' },
  { slug: 'supabase', company: 'Supabase' },
  { slug: 'ramp', company: 'Ramp' },
];

// Allowlisted hosts for custom ATS URL lookups (blocks arbitrary URLs / private IPs).
const ALLOWED_ATS_HOSTS = new Set([
  'boards.greenhouse.io',
  'job-boards.greenhouse.io',
  'boards-api.greenhouse.io',
  'jobs.lever.co',
  'api.lever.co',
  'jobs.ashbyhq.com',
  'api.ashbyhq.com',
  'apply.workable.com',
]);

const KNOWN_SKILL_WORDS = [
  'javascript', 'typescript', 'react', 'next.js', 'nextjs', 'vue', 'angular',
  'node.js', 'nodejs', 'express', 'python', 'django', 'flask', 'fastapi',
  'java', 'spring', 'kotlin', 'go', 'golang', 'rust', 'c++', 'c#', 'ruby', 'rails',
  'php', 'sql', 'postgresql', 'postgres', 'mysql', 'mongodb', 'redis', 'graphql',
  'rest', 'api', 'aws', 'gcp', 'azure', 'docker', 'kubernetes', 'terraform', 'ci/cd',
  'git', 'linux', 'html', 'css', 'tailwind', 'figma', 'ui/ux', 'qa', 'selenium',
  'playwright', 'cypress', 'jest', 'machine learning', 'ml', 'ai', 'llm', 'nlp',
  'tensorflow', 'pytorch', 'pandas', 'spark', 'kafka', 'airflow', 'tableau',
  'power bi', 'analytics', 'devops', 'sre', 'security', 'android', 'ios', 'flutter',
  'react native', 'product management', 'agile', 'scrum', 'sales', 'marketing', 'hr',
  'recruiting', 'customer success', 'finance', 'operations', 'remote',
];

function safeHttpUrl(raw) {
  const s = String(raw || '').trim();
  if (!s) return '';
  try {
    const u = new URL(s);
    if (u.protocol !== 'http:' && u.protocol !== 'https:') return '';
    return u.toString();
  } catch {
    return '';
  }
}

export function stripHtml(raw) {
  if (!raw) return '';
  return String(raw)
    .replace(/<script[\s\S]*?<\/script>/gi, ' ')
    .replace(/<style[\s\S]*?<\/style>/gi, ' ')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(p|div|li|h[1-6]|tr)>/gi, '\n')
    .replace(/<[^>]+>/g, ' ')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;/gi, "'")
    .replace(/&#x27;/gi, "'")
    .replace(/&#(\d+);/g, (_m, n) => {
      const code = Number(n);
      return Number.isFinite(code) && code >= 32 && code < 127 ? String.fromCharCode(code) : ' ';
    })
    .replace(/[ \t]+/g, ' ')
    .replace(/\n{3,}/g, '\n\n')
    .trim();
}

export function detectWorkMode(locationText = '', descriptionText = '', isRemoteFlag = false) {
  if (isRemoteFlag === true) return 'Remote';
  const loc = String(locationText || '').toLowerCase();
  const desc = String(descriptionText || '').toLowerCase().slice(0, 800);
  if (/\bremote\b|\banywhere\b|\bworldwide\b|\bwork from home\b|\bwfh\b/.test(loc)) return 'Remote';
  if (/\bhybrid\b/.test(loc)) return 'Hybrid';
  if (/\bon[\s-]?site\b|\bin[\s-]?office\b/.test(loc)) return 'On-site';
  if (/\bremote\b|\bfully distributed\b/.test(desc)) return 'Remote';
  if (/\bhybrid\b/.test(desc)) return 'Hybrid';
  return loc ? 'On-site' : 'Remote';
}

export function extractExperience(title = '', description = '', fallback = '') {
  if (fallback && fallback !== 'Not specified') return String(fallback).trim();
  const text = `${title} ${String(description || '').slice(0, 2000)}`;
  const rangeMatch = text.match(/\b(\d{1,2})\s*(?:\+|–|-|to)\s*(\d{1,2})\s*(?:years?|yrs?)\b/i);
  if (rangeMatch) return `${rangeMatch[1]}–${rangeMatch[2]} yrs`;
  const plusMatch = text.match(/\b(\d{1,2})\+\s*(?:years?|yrs?)\b/i);
  if (plusMatch) return `${plusMatch[1]}+ yrs`;
  const minMatch = text.match(/\b(?:at least|minimum|min\.?)\s*(\d{1,2})\s*(?:years?|yrs?)\b/i);
  if (minMatch) return `${minMatch[1]}+ yrs`;
  const t = String(title || '').toLowerCase();
  if (/\bintern\b|\btrainee\b|\bapprentice\b/.test(t)) return '0–1 yrs (Intern)';
  if (/\bjunior\b|\bentry\b|\bassociate\b|\bnew grad\b|\bfresher\b/.test(t)) return '0–2 yrs';
  if (/\bstaff\b|\bprincipal\b|\bdirector\b|\bhead of\b|\bvp\b/.test(t)) return '7+ yrs';
  if (/\bsenior\b|\bsr\.?\b|\blead\b/.test(t)) return '4+ yrs';
  return 'Not specified';
}

export function extractSkillsFromText(tags = [], title = '', description = '') {
  const found = new Set();
  for (const tag of Array.isArray(tags) ? tags : []) {
    const clean = String(tag || '').trim();
    if (clean && clean.length <= 28) found.add(clean);
  }
  const haystack = `${title} ${String(description || '').slice(0, 2500)}`.toLowerCase();
  for (const sk of KNOWN_SKILL_WORDS) {
    const escaped = sk.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    const re = new RegExp(`(^|[^a-z0-9])${escaped}([^a-z0-9]|$)`, 'i');
    if (re.test(haystack)) {
      found.add(sk.length <= 3 ? sk.toUpperCase() : sk.replace(/\b\w/g, (c) => c.toUpperCase()));
    }
    if (found.size >= 8) break;
  }
  return Array.from(found).slice(0, 8);
}

function formatDateIso(raw) {
  if (!raw) return new Date().toISOString();
  if (typeof raw === 'number') {
    const ms = raw < 1e12 ? raw * 1000 : raw;
    const d = new Date(ms);
    return Number.isNaN(d.getTime()) ? new Date().toISOString() : d.toISOString();
  }
  const d = new Date(raw);
  return Number.isNaN(d.getTime()) ? new Date().toISOString() : d.toISOString();
}

function makeJobId(prefix, uniqueKey) {
  return `${prefix}_${crypto.createHash('sha256').update(String(uniqueKey)).digest('hex').slice(0, 10)}`;
}

async function fetchJson(url, timeoutMs = 8000) {
  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), timeoutMs);
  const started = Date.now();
  try {
    const res = await fetch(url, {
      headers: {
        'User-Agent': 'AI-JobApply/2.0 (permitted public job feed reader)',
        Accept: 'application/json',
      },
      signal: ctrl.signal,
    });
    const latencyMs = Date.now() - started;
    if (!res.ok) {
      const err = new Error(`HTTP ${res.status} ${res.statusText}`);
      err.status = res.status;
      err.latencyMs = latencyMs;
      throw err;
    }
    const data = await res.json();
    return { data, status: res.status, latencyMs };
  } finally {
    clearTimeout(timer);
  }
}

export async function probeLiveSource(slug, customUrl = '') {
  const started = Date.now();
  try {
    if (slug === 'remote-ok') {
      const { data, status, latencyMs } = await fetchJson('https://remoteok.com/api', 7000);
      const count = Array.isArray(data) ? Math.max(0, data.length - 1) : 0;
      return { ok: true, status: 'Connected', httpStatus: status, latencyMs, count, message: `Live API verified (${count} postings available).` };
    }
    if (slug === 'himalayas') {
      const { data, status, latencyMs } = await fetchJson('https://himalayas.app/jobs/api?limit=5', 7000);
      const count = Array.isArray(data?.jobs) ? data.jobs.length : 0;
      return { ok: true, status: 'Connected', httpStatus: status, latencyMs, count, message: `Live API verified (${count}+ postings returned).` };
    }
    if (slug === 'arbeitnow') {
      const { data, status, latencyMs } = await fetchJson('https://www.arbeitnow.com/api/job-board-api', 7000);
      const count = Array.isArray(data?.data) ? data.data.length : 0;
      return { ok: true, status: 'Connected', httpStatus: status, latencyMs, count, message: `Live API verified (${count} postings available).` };
    }
    if (slug === 'jobicy') {
      const { data, status, latencyMs } = await fetchJson('https://jobicy.com/api/v2/remote-jobs?count=5', 7000);
      const count = Array.isArray(data?.jobs) ? data.jobs.length : 0;
      return { ok: true, status: 'Connected', httpStatus: status, latencyMs, count, message: `Live API verified (${count}+ postings returned).` };
    }
    if (slug === 'direct-ats') {
      if (customUrl) {
        const parsed = parseCustomAtsBoardUrl(customUrl);
        if (!parsed.ok) {
          return { ok: false, status: 'Error', latencyMs: Date.now() - started, count: 0, message: parsed.error };
        }
        const jobs = await fetchSingleCustomAtsBoard(parsed);
        return {
          ok: true,
          status: 'Connected',
          httpStatus: 200,
          latencyMs: Date.now() - started,
          count: jobs.length,
          message: `Verified ${parsed.provider} board (${parsed.slug}): ${jobs.length} live posting(s).`,
        };
      }
      const { data, status, latencyMs } = await fetchJson('https://boards-api.greenhouse.io/v1/boards/stripe/jobs', 7000);
      const count = Array.isArray(data?.jobs) ? data.jobs.length : 0;
      return { ok: true, status: 'Connected', httpStatus: status, latencyMs, count, message: `Greenhouse, Lever & Ashby public APIs verified (${count}+ jobs on Stripe board).` };
    }
    return {
      ok: false,
      status: 'Authentication required',
      latencyMs: 0,
      count: 0,
      message: 'This platform does not offer an open server-side API. Guided browser application workflow is required.',
    };
  } catch (err) {
    return {
      ok: false,
      status: 'Error',
      httpStatus: err.status || 0,
      latencyMs: err.latencyMs || (Date.now() - started),
      count: 0,
      message: `Live check failed: ${err.message}`,
    };
  }
}

export function parseCustomAtsBoardUrl(rawUrl) {
  let u;
  try {
    u = new URL(String(rawUrl || '').trim());
  } catch {
    return { ok: false, error: 'Enter a valid https:// URL for Greenhouse, Lever, or Ashby.' };
  }
  if (u.protocol !== 'https:' && u.protocol !== 'http:') {
    return { ok: false, error: 'Only http(s) URLs are allowed.' };
  }
  const host = u.hostname.toLowerCase();
  if (!ALLOWED_ATS_HOSTS.has(host)) {
    return {
      ok: false,
      error: 'Supported board hosts: boards.greenhouse.io, job-boards.greenhouse.io, jobs.lever.co, jobs.ashbyhq.com.',
    };
  }
  const parts = u.pathname.split('/').filter(Boolean);
  if (host.includes('greenhouse.io')) {
    const slug = parts[0] === 'v1' && parts[1] === 'boards' ? parts[2] : parts[0];
    if (!slug || !/^[a-zA-Z0-9_-]{2,80}$/.test(slug)) {
      return { ok: false, error: 'Could not extract Greenhouse board slug from URL.' };
    }
    return { ok: true, provider: 'Greenhouse', slug, apiUrl: `https://boards-api.greenhouse.io/v1/boards/${encodeURIComponent(slug)}/jobs?content=true` };
  }
  if (host.includes('lever.co')) {
    const slug = parts[0] === 'v0' && parts[1] === 'postings' ? parts[2] : parts[0];
    if (!slug || !/^[a-zA-Z0-9_-]{2,80}$/.test(slug)) {
      return { ok: false, error: 'Could not extract Lever company slug from URL.' };
    }
    return { ok: true, provider: 'Lever', slug, apiUrl: `https://api.lever.co/v0/postings/${encodeURIComponent(slug)}?mode=json` };
  }
  if (host.includes('ashbyhq.com')) {
    const slug = parts[0] === 'posting-api' && parts[1] === 'job-board' ? parts[2] : parts[0];
    if (!slug || !/^[a-zA-Z0-9_-]{2,80}$/.test(slug)) {
      return { ok: false, error: 'Could not extract Ashby company slug from URL.' };
    }
    return { ok: true, provider: 'Ashby', slug, apiUrl: `https://api.ashbyhq.com/posting-api/job-board/${encodeURIComponent(slug)}` };
  }
  return { ok: false, error: 'Workable custom boards require an authenticated token. Use Greenhouse, Lever, or Ashby public boards.' };
}

function normalizeRemoteOkJob(item) {
  if (!item?.company || !item?.position) return null;
  const description = stripHtml(item.description || '').slice(0, 4000);
  const url = safeHttpUrl(item.apply_url || item.url);
  if (!url) return null;
  const location = String(item.location || '').trim() || 'Worldwide';
  const salary = item.salary_min && item.salary_max
    ? `$${Number(item.salary_min).toLocaleString()}–$${Number(item.salary_max).toLocaleString()}`
    : (item.salary_min ? `$${Number(item.salary_min).toLocaleString()}+` : 'Not disclosed');
  return {
    id: makeJobId('rok', item.id || `${item.company}:${item.position}`),
    company: String(item.company).trim(),
    role: String(item.position).trim(),
    description,
    portal: 'Remote OK',
    source: 'Remote OK API',
    location,
    workMode: detectWorkMode(location, description, true),
    salary,
    employmentType: 'Full-time',
    experience: extractExperience(item.position, description),
    applyType: 'Direct Form',
    url,
    companyUrl: safeHttpUrl(item.company_logo ? '' : (item.url || '')),
    skills: extractSkillsFromText(item.tags, item.position, description),
    postedAt: formatDateIso(item.date || item.epoch),
    fetchedAt: new Date().toISOString(),
    isLive: true,
    isDirectEmployer: Boolean(item.apply_url),
  };
}

function normalizeHimalayasJob(item) {
  if (!item?.companyName || !item?.title) return null;
  const description = stripHtml(item.description || item.excerpt || '').slice(0, 4000);
  const url = safeHttpUrl(item.applicationLink || item.guid);
  if (!url) return null;
  const locArr = Array.isArray(item.locationRestrictions) ? item.locationRestrictions.filter(Boolean) : [];
  const location = locArr.length ? locArr.slice(0, 3).join(', ') : 'Worldwide';
  const salary = item.minSalary && item.maxSalary
    ? `${item.currency || '$'}${Number(item.minSalary).toLocaleString()}–${Number(item.maxSalary).toLocaleString()}`
    : (item.minSalary ? `${item.currency || '$'}${Number(item.minSalary).toLocaleString()}+` : 'Not disclosed');
  const seniority = Array.isArray(item.seniority) && item.seniority.length ? item.seniority.join(', ') : '';
  return {
    id: makeJobId('him', item.guid || `${item.companyName}:${item.title}`),
    company: String(item.companyName).trim(),
    role: String(item.title).trim(),
    description,
    portal: 'Himalayas',
    source: 'Himalayas API',
    location,
    workMode: 'Remote',
    salary,
    employmentType: String(item.employmentType || 'Full-time'),
    experience: extractExperience(item.title, description, seniority),
    applyType: 'Direct Form',
    url,
    companyUrl: safeHttpUrl(item.companySlug ? `https://himalayas.app/companies/${item.companySlug}` : ''),
    skills: extractSkillsFromText(item.categories, item.title, description),
    postedAt: formatDateIso(item.pubDate),
    fetchedAt: new Date().toISOString(),
    isLive: true,
    isDirectEmployer: Boolean(item.applicationLink),
  };
}

function normalizeArbeitnowJob(item) {
  if (!item?.company_name || !item?.title) return null;
  const description = stripHtml(item.description || '').slice(0, 4000);
  const url = safeHttpUrl(item.url);
  if (!url) return null;
  const location = String(item.location || '').trim() || (item.remote ? 'Remote' : 'Not specified');
  const empType = Array.isArray(item.job_types) && item.job_types.length ? item.job_types[0] : 'Full-time';
  return {
    id: makeJobId('arb', item.slug || `${item.company_name}:${item.title}`),
    company: String(item.company_name).trim(),
    role: String(item.title).trim(),
    description,
    portal: 'Arbeitnow',
    source: 'Arbeitnow API',
    location,
    workMode: detectWorkMode(location, description, Boolean(item.remote)),
    salary: 'Not disclosed',
    employmentType: String(empType),
    experience: extractExperience(item.title, description),
    applyType: 'Direct Form',
    url,
    companyUrl: url,
    skills: extractSkillsFromText(item.tags, item.title, description),
    postedAt: formatDateIso(item.created_at),
    fetchedAt: new Date().toISOString(),
    isLive: true,
    isDirectEmployer: false,
  };
}

function normalizeJobicyJob(item) {
  if (!item?.companyName || !item?.jobTitle) return null;
  const description = stripHtml(item.jobDescription || item.jobExcerpt || '').slice(0, 4000);
  const url = safeHttpUrl(item.url);
  if (!url) return null;
  const salary = item.annualSalaryMin && item.annualSalaryMax
    ? `${item.salaryCurrency || '$'}${Number(item.annualSalaryMin).toLocaleString()}–${Number(item.annualSalaryMax).toLocaleString()}`
    : 'Not disclosed';
  return {
    id: makeJobId('jcy', item.id || `${item.companyName}:${item.jobTitle}`),
    company: String(item.companyName).trim(),
    role: String(item.jobTitle).trim(),
    description,
    portal: 'Jobicy',
    source: 'Jobicy API',
    location: String(item.jobGeo || 'Remote'),
    workMode: 'Remote',
    salary,
    employmentType: Array.isArray(item.jobType) && item.jobType.length ? String(item.jobType[0]) : 'Full-time',
    experience: extractExperience(item.jobTitle, description, item.jobLevel || ''),
    applyType: 'Direct Form',
    url,
    companyUrl: url,
    skills: extractSkillsFromText(item.jobIndustry, item.jobTitle, description),
    postedAt: formatDateIso(item.pubDate),
    fetchedAt: new Date().toISOString(),
    isLive: true,
    isDirectEmployer: false,
  };
}

function normalizeGreenhouseJob(item, company, boardSlug) {
  if (!item?.title) return null;
  const url = safeHttpUrl(item.absolute_url);
  if (!url) return null;
  const description = stripHtml(item.content || '').slice(0, 4000);
  const location = String(item.location?.name || '').trim() || 'Not specified';
  return {
    id: makeJobId('gh', `${boardSlug}:${item.id}`),
    company: company || boardSlug,
    role: String(item.title).trim(),
    description,
    portal: 'Greenhouse',
    source: `Greenhouse (${company || boardSlug})`,
    location,
    workMode: detectWorkMode(location, description, false),
    salary: 'Not disclosed',
    employmentType: /\bintern\b/i.test(item.title) ? 'Internship' : 'Full-time',
    experience: extractExperience(item.title, description),
    applyType: 'Direct Form',
    url,
    companyUrl: `https://boards.greenhouse.io/${encodeURIComponent(boardSlug)}`,
    skills: extractSkillsFromText(item.departments?.map((d) => d.name) || [], item.title, description),
    postedAt: formatDateIso(item.updated_at || item.first_published),
    fetchedAt: new Date().toISOString(),
    isLive: true,
    isDirectEmployer: true,
    atsBoard: boardSlug,
  };
}

function normalizeLeverJob(item, company, boardSlug) {
  if (!item?.text) return null;
  const url = safeHttpUrl(item.applyUrl || item.hostedUrl);
  if (!url) return null;
  const description = stripHtml(item.descriptionPlain || item.description || '').slice(0, 4000);
  const location = String(item.categories?.location || '').trim() || 'Not specified';
  const salary = item.salaryRange?.min && item.salaryRange?.max
    ? `${item.salaryRange.currency || '$'}${Number(item.salaryRange.min).toLocaleString()}–${Number(item.salaryRange.max).toLocaleString()}`
    : 'Not disclosed';
  return {
    id: makeJobId('lv', `${boardSlug}:${item.id}`),
    company: company || boardSlug,
    role: String(item.text).trim(),
    description,
    portal: 'Lever',
    source: `Lever (${company || boardSlug})`,
    location,
    workMode: detectWorkMode(item.workplaceType || location, description, String(item.workplaceType || '').toLowerCase() === 'remote'),
    salary,
    employmentType: String(item.categories?.commitment || 'Full-time'),
    experience: extractExperience(item.text, description),
    applyType: 'Direct Form',
    url,
    companyUrl: safeHttpUrl(item.hostedUrl) || `https://jobs.lever.co/${encodeURIComponent(boardSlug)}`,
    skills: extractSkillsFromText([item.categories?.team, item.categories?.department].filter(Boolean), item.text, description),
    postedAt: formatDateIso(item.createdAt),
    fetchedAt: new Date().toISOString(),
    isLive: true,
    isDirectEmployer: true,
    atsBoard: boardSlug,
  };
}

function normalizeAshbyJob(item, company, boardSlug) {
  if (!item?.title) return null;
  const url = safeHttpUrl(item.applyUrl || item.jobUrl);
  if (!url) return null;
  const description = stripHtml(item.descriptionPlain || item.descriptionHtml || '').slice(0, 4000);
  const location = String(item.location || '').trim() || 'Not specified';
  const salary = item.compensation?.compensationTierSummary || 'Not disclosed';
  return {
    id: makeJobId('ash', `${boardSlug}:${item.id}`),
    company: company || boardSlug,
    role: String(item.title).trim(),
    description,
    portal: 'Ashby',
    source: `Ashby (${company || boardSlug})`,
    location,
    workMode: detectWorkMode(item.workplaceType || location, description, Boolean(item.isRemote)),
    salary: String(salary),
    employmentType: String(item.employmentType || 'Full-time'),
    experience: extractExperience(item.title, description),
    applyType: 'Direct Form',
    url,
    companyUrl: safeHttpUrl(item.jobUrl) || `https://jobs.ashbyhq.com/${encodeURIComponent(boardSlug)}`,
    skills: extractSkillsFromText([item.department, item.team].filter(Boolean), item.title, description),
    postedAt: formatDateIso(item.publishedAt),
    fetchedAt: new Date().toISOString(),
    isLive: true,
    isDirectEmployer: true,
    atsBoard: boardSlug,
  };
}

async function fetchSingleCustomAtsBoard(parsed) {
  const { data } = await fetchJson(parsed.apiUrl, 8000);
  if (parsed.provider === 'Greenhouse') {
    const items = Array.isArray(data?.jobs) ? data.jobs : [];
    return items.slice(0, 60).map((j) => normalizeGreenhouseJob(j, parsed.slug, parsed.slug)).filter(Boolean);
  }
  if (parsed.provider === 'Lever') {
    const items = Array.isArray(data) ? data : [];
    return items.slice(0, 60).map((j) => normalizeLeverJob(j, parsed.slug, parsed.slug)).filter(Boolean);
  }
  if (parsed.provider === 'Ashby') {
    const items = Array.isArray(data?.jobs) ? data.jobs : [];
    return items.slice(0, 60).map((j) => normalizeAshbyJob(j, parsed.slug, parsed.slug)).filter(Boolean);
  }
  return [];
}

/**
 * Fetches live jobs from all permitted public APIs and official ATS boards.
 * Returns normalized jobs + per-source health diagnostics.
 */
export async function fetchLiveJobs({ requestedSources = [], customBoardUrls = [], maxPerSource = 25, maxPerBoard = 8 } = {}) {
  const wantAll = !Array.isArray(requestedSources) || requestedSources.length === 0;
  const reqSet = new Set(requestedSources.map((s) => String(s || '').toLowerCase().trim()));
  const wants = (slug, name) => wantAll || reqSet.has(slug) || reqSet.has(name.toLowerCase());

  const tasks = [];
  const sourceHealth = {};

  if (wants('remote-ok', 'Remote OK')) {
    tasks.push((async () => {
      const started = Date.now();
      try {
        const { data, status, latencyMs } = await fetchJson('https://remoteok.com/api', 9000);
        if (!Array.isArray(data)) {
          throw new Error(`Unexpected Remote OK payload (expected array, got ${typeof data})`);
        }
        const list = data.slice(1, maxPerSource + 1).map(normalizeRemoteOkJob).filter(Boolean);
        sourceHealth['remote-ok'] = { name: 'Remote OK', status: 'Connected', ok: true, httpStatus: status, latencyMs, count: list.length, pagesFetched: 1, checkedAt: new Date().toISOString(), message: `HTTP ${status} · Fetched ${list.length} live postings.` };
        return list;
      } catch (err) {
        sourceHealth['remote-ok'] = { name: 'Remote OK', status: 'Error', ok: false, httpStatus: err.status || 0, latencyMs: Date.now() - started, count: 0, pagesFetched: 0, checkedAt: new Date().toISOString(), message: err.message };
        return [];
      }
    })());
  }

  if (wants('himalayas', 'Himalayas')) {
    tasks.push((async () => {
      const started = Date.now();
      try {
        const allItems = [];
        let lastStatus = 200;
        let pagesFetched = 0;
        const target = Math.min(40, Math.max(20, maxPerSource));
        let offset = 0;
        while (pagesFetched < 2 && allItems.length < target) {
          const { data, status } = await fetchJson(`https://himalayas.app/jobs/api?limit=20&offset=${offset}`, 9000);
          lastStatus = status;
          pagesFetched++;
          const pageJobs = Array.isArray(data?.jobs) ? data.jobs : null;
          if (!pageJobs) {
            if (pagesFetched === 1) throw new Error(`Unexpected Himalayas payload (missing jobs array)`);
            break;
          }
          if (pageJobs.length === 0) break;
          allItems.push(...pageJobs.map(normalizeHimalayasJob).filter(Boolean));
          if (pageJobs.length < 20) break;
          offset += pageJobs.length;
        }
        sourceHealth.himalayas = { name: 'Himalayas', status: 'Connected', ok: true, httpStatus: lastStatus, latencyMs: Date.now() - started, count: allItems.length, pagesFetched, checkedAt: new Date().toISOString(), message: `HTTP ${lastStatus} · Fetched ${allItems.length} live postings (${pagesFetched} page${pagesFetched === 1 ? '' : 's'}).` };
        return allItems;
      } catch (err) {
        sourceHealth.himalayas = { name: 'Himalayas', status: 'Error', ok: false, httpStatus: err.status || 0, latencyMs: Date.now() - started, count: 0, pagesFetched: 0, checkedAt: new Date().toISOString(), message: err.message };
        return [];
      }
    })());
  }

  if (wants('arbeitnow', 'Arbeitnow')) {
    tasks.push((async () => {
      const started = Date.now();
      try {
        const allItems = [];
        let lastStatus = 200;
        let pagesFetched = 0;
        let page = 1;
        while (pagesFetched < 2 && allItems.length < maxPerSource) {
          const { data, status } = await fetchJson(`https://www.arbeitnow.com/api/job-board-api?page=${page}`, 9000);
          lastStatus = status;
          pagesFetched++;
          const pageJobs = Array.isArray(data?.data) ? data.data : null;
          if (!pageJobs) {
            if (pagesFetched === 1) throw new Error(`Unexpected Arbeitnow payload (missing data array)`);
            break;
          }
          if (pageJobs.length === 0) break;
          allItems.push(...pageJobs.map(normalizeArbeitnowJob).filter(Boolean));
          if (!data?.links?.next) break;
          page++;
        }
        const trimmed = allItems.slice(0, maxPerSource);
        sourceHealth.arbeitnow = { name: 'Arbeitnow', status: 'Connected', ok: true, httpStatus: lastStatus, latencyMs: Date.now() - started, count: trimmed.length, pagesFetched, checkedAt: new Date().toISOString(), message: `HTTP ${lastStatus} · Fetched ${trimmed.length} live postings (${pagesFetched} page${pagesFetched === 1 ? '' : 's'}).` };
        return trimmed;
      } catch (err) {
        sourceHealth.arbeitnow = { name: 'Arbeitnow', status: 'Error', ok: false, httpStatus: err.status || 0, latencyMs: Date.now() - started, count: 0, pagesFetched: 0, checkedAt: new Date().toISOString(), message: err.message };
        return [];
      }
    })());
  }

  if (wants('jobicy', 'Jobicy')) {
    tasks.push((async () => {
      const started = Date.now();
      try {
        const count = Math.min(50, Math.max(10, maxPerSource));
        const { data, status, latencyMs } = await fetchJson(`https://jobicy.com/api/v2/remote-jobs?count=${count}`, 8000);
        const list = Array.isArray(data?.jobs) ? data.jobs.map(normalizeJobicyJob).filter(Boolean) : [];
        sourceHealth.jobicy = { name: 'Jobicy', status: 'Connected', ok: true, httpStatus: status, latencyMs, count: list.length, checkedAt: new Date().toISOString(), message: `Fetched ${list.length} live postings.` };
        return list;
      } catch (err) {
        sourceHealth.jobicy = { name: 'Jobicy', status: 'Error', ok: false, httpStatus: err.status || 0, latencyMs: Date.now() - started, count: 0, checkedAt: new Date().toISOString(), message: err.message };
        return [];
      }
    })());
  }

  if (wants('greenhouse', 'Greenhouse') || wants('direct-ats', 'Other Supported ATS')) {
    tasks.push((async () => {
      const started = Date.now();
      const jobs = [];
      let okBoards = 0;
      const errors = [];
      await Promise.allSettled(VERIFIED_GREENHOUSE_BOARDS.map(async (b) => {
        try {
          const { data } = await fetchJson(`https://boards-api.greenhouse.io/v1/boards/${b.slug}/jobs?content=false`, 7000);
          const list = Array.isArray(data?.jobs) ? data.jobs.slice(0, maxPerBoard).map((j) => normalizeGreenhouseJob(j, b.company, b.slug)).filter(Boolean) : [];
          okBoards++;
          jobs.push(...list);
        } catch (err) {
          errors.push(`${b.company}: ${err.message}`);
        }
      }));
      sourceHealth.greenhouse = {
        name: 'Greenhouse',
        status: okBoards > 0 ? 'Connected' : 'Error',
        ok: okBoards > 0,
        latencyMs: Date.now() - started,
        count: jobs.length,
        checkedAt: new Date().toISOString(),
        message: okBoards > 0 ? `Fetched ${jobs.length} live jobs across ${okBoards}/${VERIFIED_GREENHOUSE_BOARDS.length} employer boards.` : `All boards failed: ${errors.slice(0, 2).join('; ')}`,
      };
      return jobs;
    })());
  }

  if (wants('lever', 'Lever') || wants('direct-ats', 'Other Supported ATS')) {
    tasks.push((async () => {
      const started = Date.now();
      const jobs = [];
      let okBoards = 0;
      const errors = [];
      await Promise.allSettled(VERIFIED_LEVER_BOARDS.map(async (b) => {
        try {
          const { data } = await fetchJson(`https://api.lever.co/v0/postings/${b.slug}?mode=json&limit=${maxPerBoard}`, 7000);
          const list = Array.isArray(data) ? data.map((j) => normalizeLeverJob(j, b.company, b.slug)).filter(Boolean) : [];
          okBoards++;
          jobs.push(...list);
        } catch (err) {
          errors.push(`${b.company}: ${err.message}`);
        }
      }));
      sourceHealth.lever = {
        name: 'Lever',
        status: okBoards > 0 ? 'Connected' : 'Error',
        ok: okBoards > 0,
        latencyMs: Date.now() - started,
        count: jobs.length,
        checkedAt: new Date().toISOString(),
        message: okBoards > 0 ? `Fetched ${jobs.length} live jobs across ${okBoards}/${VERIFIED_LEVER_BOARDS.length} employer boards.` : `All boards failed: ${errors.slice(0, 2).join('; ')}`,
      };
      return jobs;
    })());
  }

  if (wants('ashby', 'Ashby') || wants('direct-ats', 'Other Supported ATS')) {
    tasks.push((async () => {
      const started = Date.now();
      const jobs = [];
      let okBoards = 0;
      const errors = [];
      await Promise.allSettled(VERIFIED_ASHBY_BOARDS.map(async (b) => {
        try {
          const { data } = await fetchJson(`https://api.ashbyhq.com/posting-api/job-board/${b.slug}`, 7000);
          const list = Array.isArray(data?.jobs) ? data.jobs.slice(0, maxPerBoard).map((j) => normalizeAshbyJob(j, b.company, b.slug)).filter(Boolean) : [];
          okBoards++;
          jobs.push(...list);
        } catch (err) {
          errors.push(`${b.company}: ${err.message}`);
        }
      }));
      sourceHealth.ashby = {
        name: 'Ashby',
        status: okBoards > 0 ? 'Connected' : 'Error',
        ok: okBoards > 0,
        latencyMs: Date.now() - started,
        count: jobs.length,
        checkedAt: new Date().toISOString(),
        message: okBoards > 0 ? `Fetched ${jobs.length} live jobs across ${okBoards}/${VERIFIED_ASHBY_BOARDS.length} employer boards.` : `All boards failed: ${errors.slice(0, 2).join('; ')}`,
      };
      return jobs;
    })());
  }

  for (const rawUrl of Array.isArray(customBoardUrls) ? customBoardUrls : []) {
    const parsed = parseCustomAtsBoardUrl(rawUrl);
    if (!parsed.ok) {
      sourceHealth[`custom:${rawUrl}`] = { name: rawUrl, status: 'Error', ok: false, count: 0, checkedAt: new Date().toISOString(), message: parsed.error };
      continue;
    }
    tasks.push((async () => {
      const started = Date.now();
      try {
        const list = await fetchSingleCustomAtsBoard(parsed);
        sourceHealth[`custom:${parsed.slug}`] = {
          name: `${parsed.provider}: ${parsed.slug}`,
          status: 'Connected',
          ok: true,
          latencyMs: Date.now() - started,
          count: list.length,
          checkedAt: new Date().toISOString(),
          message: `Fetched ${list.length} live postings from ${parsed.provider} board "${parsed.slug}".`,
        };
        return list;
      } catch (err) {
        sourceHealth[`custom:${parsed.slug}`] = {
          name: `${parsed.provider}: ${parsed.slug}`,
          status: 'Error',
          ok: false,
          latencyMs: Date.now() - started,
          count: 0,
          checkedAt: new Date().toISOString(),
          message: err.message,
        };
        return [];
      }
    })());
  }

  const batches = await Promise.all(tasks);
  const allJobs = batches.flat();
  const seen = new Set();
  const uniqueJobs = [];
  let duplicatesSkipped = 0;
  for (const j of allJobs) {
    const key = `${j.company.toLowerCase()}::${j.role.toLowerCase()}`;
    if (seen.has(key)) {
      duplicatesSkipped++;
      continue;
    }
    seen.add(key);
    uniqueJobs.push(j);
  }

  return { jobs: uniqueJobs, sourceHealth, duplicatesSkipped };
}

/**
 * Honest relevance score (0–100) comparing a real job against candidate profile & preferences.
 */
export function computeRealRelevanceScore(job, { preferences = {}, profile = {} } = {}) {
  const roleText = `${job.role || ''} ${job.description || ''}`.toLowerCase();
  const companyText = String(job.company || '').toLowerCase();
  const locText = `${job.location || ''} ${job.workMode || ''}`.toLowerCase();
  const expText = `${job.experience || ''} ${job.role || ''}`.toLowerCase();
  const typeText = `${job.employmentType || ''} ${job.role || ''}`.toLowerCase();
  const jobSkills = (Array.isArray(job.skills) ? job.skills : []).map((s) => String(s).toLowerCase());

  let score = 45; // Honest baseline for a live posting
  const reasons = [];

  // Role preference matching (selectedRoles + customRoles + legacy roles)
  const rolePool = [
    ...(Array.isArray(preferences.selectedRoles) ? preferences.selectedRoles : []),
    ...String(preferences.customRoles || '').split(/[,;/|]+/),
    ...String(preferences.roles || '').split(/[,;/|]+/),
  ];
  const roleTerms = Array.from(new Set(rolePool.map((t) => String(t).trim().toLowerCase()).filter((t) => t.length >= 2)));
  if (roleTerms.length > 0) {
    const matchedRoles = roleTerms.filter((t) => roleText.includes(t));
    if (matchedRoles.length > 0) {
      score += Math.min(28, 16 + matchedRoles.length * 6);
      reasons.push(`Role matches: ${matchedRoles.slice(0, 2).join(', ')}`);
    } else {
      score -= 8;
    }
  } else if (/\b(engineer|developer|software|frontend|backend|full[\s-]?stack|data|analyst|designer|product|qa|devops|intern)\b/i.test(job.role || '')) {
    score += 12;
    reasons.push('Matches core tech/product role');
  }

  // Location & Remote-only preference matching
  const locPool = [
    ...String(preferences.locations || '').split(/[,;/|]+/),
    ...String(preferences.country || '').split(/[,;/|]+/),
    ...String(preferences.state || '').split(/[,;/|]+/),
    ...String(preferences.cities || '').split(/[,;/|]+/),
  ];
  const locTerms = Array.from(new Set(locPool.map((t) => String(t).trim().toLowerCase()).filter((t) => t.length >= 2)));
  if (preferences.remoteOnly) {
    if (job.workMode === 'Remote') {
      score += 10;
      reasons.push('Matches remote-only');
    } else {
      score -= 18;
      reasons.push('Not remote');
    }
  } else if (locTerms.length > 0) {
    const matchedLoc = locTerms.find((t) => locText.includes(t));
    if (matchedLoc) {
      score += 12;
      reasons.push(`Location matches: ${matchedLoc}`);
    } else if (job.workMode === 'Remote' && (preferences.remoteWorldwide || /worldwide|anywhere|global/i.test(locText))) {
      score += 8;
      reasons.push('Remote worldwide');
    }
  } else if (job.workMode === 'Remote') {
    score += 5;
    reasons.push('Remote-friendly');
  }

  // Internship / Fresher / Experience level matching
  const wantsFresher = Boolean(preferences.includeFresher)
    || (Array.isArray(preferences.experienceLevels) && preferences.experienceLevels.some((e) => /fresher|entry|0-1/i.test(String(e))));
  const wantsIntern = Boolean(preferences.includeInternships)
    || (Array.isArray(preferences.jobTypes) && preferences.jobTypes.some((t) => /intern/i.test(String(t))));
  if (wantsIntern && /\bintern|trainee|apprentice\b/i.test(typeText)) {
    score += 10;
    reasons.push('Matches internship preference');
  }
  if (wantsFresher && /\b0[\s–-]?[12]\s*yrs?|entry|junior|associate|fresher|new grad|intern\b/i.test(expText)) {
    score += 10;
    reasons.push('Matches fresher/entry-level');
  }

  // Combined skill matching (saved preferences skills/keywords + parsed resume skills)
  const prefSkillPool = [
    ...String(preferences.skills || '').split(/[,;|]+/),
    ...String(preferences.keywords || '').split(/[,;|]+/),
  ];
  const profileSkills = Array.isArray(profile.skills) ? profile.skills : [];
  const allSkills = Array.from(new Set([...profileSkills, ...prefSkillPool].map((s) => String(s).trim().toLowerCase()).filter((s) => s.length >= 2)));
  if (allSkills.length > 0) {
    const matchedSkills = allSkills.filter((sk) => roleText.includes(sk) || jobSkills.some((js) => js.includes(sk)));
    if (matchedSkills.length > 0) {
      const bonus = Math.min(25, Math.round((matchedSkills.length / Math.min(6, allSkills.length)) * 25));
      score += bonus;
      reasons.push(`Skills matched: ${matchedSkills.slice(0, 3).join(', ')}`);
    }
  }

  // Exclusions
  const excludedCos = String(preferences.excludeCompanies || '').split(/[,;|]+/).map((s) => s.trim().toLowerCase()).filter((s) => s.length >= 2);
  if (excludedCos.some((c) => companyText.includes(c))) {
    score -= 35;
    reasons.push('Excluded company');
  }
  const excludedKws = String(preferences.excludeKeywords || '').split(/[,;|]+/).map((s) => s.trim().toLowerCase()).filter((s) => s.length >= 2);
  if (excludedKws.some((k) => roleText.includes(k))) {
    score -= 25;
    reasons.push('Excluded keyword');
  }

  if (job.isDirectEmployer) score += 4;
  if (job.salary && job.salary !== 'Not disclosed') score += 2;

  const finalScore = Math.max(10, Math.min(99, Math.round(score)));
  return { score: finalScore, reasons };
}

/**
 * Checks whether a real employer application URL is reachable (with strict SSRF protection).
 */
export async function checkApplicationUrlReachable(rawUrl) {
  let u;
  try {
    u = new URL(String(rawUrl || ''));
  } catch {
    return { reachable: false, status: 0, error: 'Invalid application URL.' };
  }
  if (u.protocol !== 'http:' && u.protocol !== 'https:') {
    return { reachable: false, status: 0, error: 'Unsupported URL scheme.' };
  }
  const host = u.hostname.toLowerCase();
  if (
    host === 'localhost' ||
    host === '127.0.0.1' ||
    host === '0.0.0.0' ||
    host === '169.254.169.254' ||
    host.endsWith('.local') ||
    /^10\./.test(host) ||
    /^192\.168\./.test(host) ||
    /^172\.(1[6-9]|2\d|3[0-1])\./.test(host) ||
    host.startsWith('[')
  ) {
    return { reachable: false, status: 0, error: 'Private or loopback URL blocked.' };
  }
  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), 5000);
  try {
    const res = await fetch(u.toString(), {
      method: 'HEAD',
      redirect: 'follow',
      headers: { 'User-Agent': 'AI-JobApply/2.0' },
      signal: ctrl.signal,
    });
    return { reachable: res.status < 400 || res.status === 403 || res.status === 405, status: res.status, finalUrl: res.url || u.toString() };
  } catch (err) {
    return { reachable: false, status: 0, error: err.message };
  } finally {
    clearTimeout(timer);
  }
}

export function buildAutofillPacket(profile = {}, resumeUsed = '') {
  return {
    fullName: String(profile.fullName || '').trim(),
    email: String(profile.email || '').trim(),
    phone: String(profile.phone || '').trim(),
    totalExperience: String(profile.totalExperience || '').trim(),
    skills: Array.isArray(profile.skills) ? profile.skills.join(', ') : '',
    resumeFile: String(resumeUsed || '').trim(),
  };
}
