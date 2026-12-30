import express from 'express';
import crypto from 'node:crypto';
import fs from 'node:fs/promises';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import ExcelJS from 'exceljs';
import {
  DOMAIN_CATALOG,
  buildAtsTailoredResume,
  classifyJobDomain,
  computeJdSimilarity,
  extractTextFromBuffer,
  generateAtsDocxBuffer,
  generateAtsPdfBuffer,
  getDomainBySlug,
  parseCandidateProfile,
} from './resume-engine.js';
import {
  buildAutofillPacket,
  checkApplicationUrlReachable,
  computeRealRelevanceScore,
  fetchLiveJobs,
  parseCustomAtsBoardUrl,
  probeLiveSource,
} from './jobs-engine.js';
import {
  NAUKRI_AUTH_STATES,
  NAUKRI_URLS,
  checkJobAcceptingApplications,
  clearEncryptedNaukriSession,
  evaluateJobEligibility,
  generateLocalNaukriHelperScript,
  getBrowserRuntimeStatus,
  getNaukriSessionMetadata,
  parseAuthorizedCookies,
  saveEncryptedNaukriSession,
  searchNaukriJobsReal,
  verifyNaukriSession,
} from './naukri-engine.js';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);

const app = express();
const PORT = Number(process.env.PORT) || 3000;
const HOST = '0.0.0.0';

const SITE_DIR = path.join(__dirname, 'ai_job_application_automator');
const PUBLIC_DIR = path.join(__dirname, 'public');
const DATA_DIR = path.join(__dirname, 'data');
const UPDATED_PDF_DIR = path.join(DATA_DIR, 'updated-resumes');
const STATE_FILE = path.join(DATA_DIR, 'state.json');

const PAGE_ROUTES = {
  dashboard: 'dashboard_ai_jobapply/code.html',
  'job-discovery': 'job_discovery_ai_jobapply/code.html',
  'job-preferences': 'job_preferences_ai_jobapply/code.html',
  'job-portals': 'job_portals_ai_jobapply/code.html',
  'application-automation': 'application_automation_ai_jobapply/code.html',
  'resume-manager': 'resume_manager_ai_jobapply/code.html',
  'application-tracker': 'application_tracker_ai_jobapply/code.html',
  'excel-reports': 'excel_reports_ai_jobapply/code.html',
  notifications: 'notifications_ai_jobapply/code.html',
  settings: 'settings_ai_jobapply/code.html',
};

const ROUTE_SLUGS = Object.keys(PAGE_ROUTES);
const HASH_LINK_PATTERN = new RegExp(`href="#(${ROUTE_SLUGS.join('|')})"`, 'g');

const PORTAL_CATALOG = [
  {
    slug: 'naukri',
    name: 'Naukri',
    mode: 'auto',
    modeLabel: 'Auto-apply supported',
    module: 'connectors/naukri.py',
    description: 'Compliant browser session + Easy Apply form autofill',
    defaultMethod: 'browser_session',
    defaultUrl: 'https://www.naukri.com/mnjuser/homepage',
  },
  {
    slug: 'linkedin',
    name: 'LinkedIn',
    mode: 'review',
    modeLabel: 'Easy Apply + Review',
    module: 'connectors/linkedin.py',
    description: 'Session + Easy Apply workflow (rate-limited, human-in-loop on OTP)',
    defaultMethod: 'browser_session',
    defaultUrl: 'https://www.linkedin.com/jobs/',
  },
  {
    slug: 'indeed',
    name: 'Indeed',
    mode: 'guided',
    modeLabel: 'Guided Apply',
    module: 'connectors/indeed.py',
    description: 'Discovery feed + Indeed Apply (pauses on CAPTCHA/verification)',
    defaultMethod: 'browser_session',
    defaultUrl: 'https://in.indeed.com/',
  },
  {
    slug: 'himalayas',
    name: 'Himalayas',
    mode: 'api',
    modeLabel: 'Official API',
    module: 'connectors/himalayas.py',
    description: 'Official remote jobs API + direct employer ATS redirect',
    defaultMethod: 'public_api',
    defaultUrl: 'https://himalayas.app/jobs/api',
  },
  {
    slug: 'wellfound',
    name: 'Wellfound',
    mode: 'approval',
    modeLabel: 'Approval Required',
    module: 'connectors/wellfound.py',
    description: 'Startup job search + pre-filled cover note (user approval required)',
    defaultMethod: 'browser_session',
    defaultUrl: 'https://wellfound.com/jobs',
  },
  {
    slug: 'foundit',
    name: 'Foundit',
    mode: 'auto',
    modeLabel: 'Auto-apply supported',
    module: 'connectors/foundit.py',
    description: 'Permitted browser session + Quick Apply form autofill',
    defaultMethod: 'browser_session',
    defaultUrl: 'https://www.foundit.in/',
  },
  {
    slug: 'internshala',
    name: 'Internshala',
    mode: 'auto',
    modeLabel: 'Auto-apply supported',
    module: 'connectors/internshala.py',
    description: 'Fresher/Internship discovery + verified Q&A profile autofill',
    defaultMethod: 'browser_session',
    defaultUrl: 'https://internshala.com/jobs/',
  },
  {
    slug: 'glassdoor',
    name: 'Glassdoor',
    mode: 'manual',
    modeLabel: 'Manual Apply Only',
    module: 'connectors/glassdoor.py',
    description: 'Discovery & salary insights; opens manual review link',
    defaultMethod: 'browser_session',
    defaultUrl: 'https://www.glassdoor.co.in/Job/index.htm',
  },
  {
    slug: 'remote-ok',
    name: 'Remote OK',
    mode: 'api',
    modeLabel: 'Official API',
    module: 'connectors/remoteok.py',
    description: 'Official JSON feed + direct employer ATS application',
    defaultMethod: 'public_api',
    defaultUrl: 'https://remoteok.com/api',
  },
  {
    slug: 'direct-ats',
    name: 'Other Supported ATS',
    mode: 'auto',
    modeLabel: 'Permitted Autofill',
    module: 'connectors/ats_generic.py',
    description: 'Greenhouse, Lever, Ashby & Workable direct employer forms',
    defaultMethod: 'ats_url',
    defaultUrl: '',
  },
];

const SESSION_JOB_SEEDS = {
  Naukri: [
    { company: 'Infosys Digital', role: 'Software Engineer — Full Stack', location: 'Bengaluru', workMode: 'Hybrid', salary: '₹8–12 LPA', employmentType: 'Full-time', experience: '0–2 yrs', applyType: 'Easy Apply', score: 91, skills: ['JavaScript', 'Node.js', 'SQL'], url: 'https://www.naukri.com/infosys-digital-jobs?k=Infosys%20Digital%20Software%20Engineer' },
    { company: 'Razorpay', role: 'Frontend Developer (React)', location: 'Bengaluru', workMode: 'Remote', salary: '₹12–18 LPA', employmentType: 'Full-time', experience: '1–3 yrs', applyType: 'Easy Apply', score: 89, skills: ['React', 'TypeScript', 'CSS'], url: 'https://www.naukri.com/razorpay-jobs?k=Razorpay%20Frontend%20Developer' },
    { company: 'Zoho Corp', role: 'Associate Software Developer', location: 'Chennai', workMode: 'On-site', salary: '₹6–10 LPA', employmentType: 'Full-time', experience: '0–1 yrs', applyType: 'One-Click', score: 86, skills: ['Java', 'REST APIs', 'Git'], url: 'https://www.naukri.com/zoho-jobs?k=Zoho%20Associate%20Software%20Developer' },
    { company: 'Swiggy', role: 'Backend Engineer I', location: 'Bengaluru', workMode: 'Hybrid', salary: '₹14–20 LPA', employmentType: 'Full-time', experience: '1–3 yrs', applyType: 'Easy Apply', score: 84, skills: ['Node.js', 'PostgreSQL', 'Redis'], url: 'https://www.naukri.com/swiggy-jobs?k=Swiggy%20Backend%20Engineer' },
    { company: 'Freshworks', role: 'Graduate Product Engineer', location: 'Hyderabad', workMode: 'Hybrid', salary: '₹8–13 LPA', employmentType: 'Full-time', experience: '0–1 yrs', applyType: 'Easy Apply', score: 82, skills: ['Python', 'Web', 'Testing'], url: 'https://www.naukri.com/freshworks-jobs?k=Freshworks%20Product%20Engineer' },
    { company: 'TCS NextGen', role: 'Assistant Systems Engineer', location: 'Pune', workMode: 'Hybrid', salary: '₹4–7 LPA', employmentType: 'Full-time', experience: '0–1 yrs', applyType: 'One-Click', score: 78, skills: ['Python', 'SQL', 'Cloud'], url: 'https://www.naukri.com/tcs-jobs-in-pune?k=TCS%20Assistant%20Systems%20Engineer' },
    { company: 'CRED', role: 'Web Platform Engineer', location: 'Bengaluru', workMode: 'On-site', salary: '₹18–26 LPA', employmentType: 'Full-time', experience: '1–3 yrs', applyType: 'Easy Apply', score: 88, skills: ['React', 'Performance', 'TS'], url: 'https://www.naukri.com/cred-jobs?k=CRED%20Web%20Platform%20Engineer' },
    { company: 'Meesho', role: 'SDE I — Web', location: 'Bengaluru', workMode: 'Remote', salary: '₹15–22 LPA', employmentType: 'Full-time', experience: '1–2 yrs', applyType: 'Easy Apply', score: 85, skills: ['JavaScript', 'Next.js', 'APIs'], url: 'https://www.naukri.com/meesho-jobs?k=Meesho%20SDE%20Web' },
  ],
  LinkedIn: [
    { company: 'Atlassian', role: 'Junior Software Engineer', location: 'India', workMode: 'Remote', salary: '₹18–28 LPA', employmentType: 'Full-time', experience: '0–2 yrs', applyType: 'Easy Apply', score: 90, skills: ['TypeScript', 'React', 'CI/CD'], url: 'https://www.linkedin.com/jobs/search/?keywords=Atlassian%20Software%20Engineer' },
    { company: 'Postman', role: 'Software Engineer — Web', location: 'Bengaluru', workMode: 'Hybrid', salary: '₹16–24 LPA', employmentType: 'Full-time', experience: '1–3 yrs', applyType: 'Easy Apply', score: 87, skills: ['APIs', 'Node.js', 'React'], url: 'https://www.linkedin.com/jobs/search/?keywords=Postman%20Software%20Engineer' },
    { company: 'BrowserStack', role: 'Full Stack Developer', location: 'Mumbai', workMode: 'Remote', salary: '₹14–22 LPA', employmentType: 'Full-time', experience: '1–3 yrs', applyType: 'Easy Apply', score: 83, skills: ['Ruby', 'React', 'Docker'], url: 'https://www.linkedin.com/jobs/search/?keywords=BrowserStack%20Full%20Stack' },
    { company: 'PhonePe', role: 'Software Engineer', location: 'Bengaluru', workMode: 'On-site', salary: '₹18–25 LPA', employmentType: 'Full-time', experience: '1–3 yrs', applyType: 'Direct Form', score: 80, skills: ['Java', 'Spring', 'Kafka'], url: 'https://www.linkedin.com/jobs/search/?keywords=PhonePe%20Software%20Engineer' },
  ],
  Indeed: [
    { company: 'Thoughtworks', role: 'Application Developer', location: 'Pune', workMode: 'Hybrid', salary: '₹9–14 LPA', employmentType: 'Full-time', experience: '0–2 yrs', applyType: 'Direct Form', score: 85, skills: ['TDD', 'JavaScript', 'Cloud'], url: 'https://in.indeed.com/jobs?q=Thoughtworks+Application+Developer' },
    { company: 'Deloitte USI', role: 'Software Analyst', location: 'Hyderabad', workMode: 'Hybrid', salary: '₹7–11 LPA', employmentType: 'Full-time', experience: '0–2 yrs', applyType: 'Easy Apply', score: 81, skills: ['SQL', 'Python', 'Web'], url: 'https://in.indeed.com/jobs?q=Deloitte+Software+Analyst' },
    { company: 'Capgemini', role: 'Junior Cloud Engineer', location: 'Mumbai', workMode: 'Hybrid', salary: '₹5–8 LPA', employmentType: 'Full-time', experience: '0–2 yrs', applyType: 'Easy Apply', score: 77, skills: ['AWS', 'Linux', 'Docker'], url: 'https://in.indeed.com/jobs?q=Capgemini+Cloud+Engineer' },
  ],
  Wellfound: [
    { company: 'Cal.com', role: 'Product Engineer (Remote)', location: 'Worldwide', workMode: 'Remote', salary: '$70K–$95K', employmentType: 'Full-time', experience: '1–3 yrs', applyType: 'Direct Form', score: 92, skills: ['TypeScript', 'Next.js', 'Prisma'], url: 'https://wellfound.com/company/cal-com/jobs' },
    { company: 'Dub Technologies', role: 'Full Stack Engineer', location: 'Worldwide', workMode: 'Remote', salary: '$65K–$90K', employmentType: 'Full-time', experience: '1–3 yrs', applyType: 'One-Click', score: 88, skills: ['React', 'Tailwind', 'Node.js'], url: 'https://wellfound.com/company/dub-technologies/jobs' },
  ],
  Foundit: [
    { company: 'Wipro', role: 'Project Engineer — Web Apps', location: 'Hyderabad', workMode: 'Hybrid', salary: '₹5–8 LPA', employmentType: 'Full-time', experience: '0–2 yrs', applyType: 'Easy Apply', score: 79, skills: ['HTML', 'JS', 'Node.js'], url: 'https://www.foundit.in/srp/results?query=Wipro+Web' },
    { company: 'Tech Mahindra', role: 'Associate Engineer', location: 'Noida', workMode: 'On-site', salary: '₹4–7 LPA', employmentType: 'Full-time', experience: '0–1 yrs', applyType: 'One-Click', score: 75, skills: ['Java', 'SQL', 'APIs'], url: 'https://www.foundit.in/srp/results?query=Tech+Mahindra+Engineer' },
  ],
  Internshala: [
    { company: 'Khatabook', role: 'Frontend Development Trainee', location: 'Bengaluru', workMode: 'Remote', salary: '₹25K–₹35K/mo', employmentType: 'Internship', experience: '0–1 yrs', applyType: 'One-Click', score: 89, skills: ['React', 'Tailwind', 'Git'], url: 'https://internshala.com/internships/front-end-development-internship/' },
    { company: 'Groww', role: 'Software Engineering Intern', location: 'Bengaluru', workMode: 'Hybrid', salary: '₹40K–₹50K/mo', employmentType: 'Internship', experience: '0–1 yrs', applyType: 'Easy Apply', score: 86, skills: ['JavaScript', 'APIs', 'DSA'], url: 'https://internshala.com/internships/software-development-internship/' },
  ],
  Glassdoor: [
    { company: 'Adobe', role: 'Software Development Engineer', location: 'Noida', workMode: 'Hybrid', salary: '₹18–26 LPA', employmentType: 'Full-time', experience: '0–2 yrs', applyType: 'Direct Form', score: 83, skills: ['C++', 'JS', 'Systems'], url: 'https://www.glassdoor.co.in/Jobs/Adobe-Software-Engineer-Jobs-E1090.htm' },
  ],
  'Other Supported ATS': [
    { company: 'Stripe', role: 'New Grad Software Engineer', location: 'Bengaluru', workMode: 'Hybrid', salary: '₹25–35 LPA', employmentType: 'Full-time', experience: '0–1 yrs', applyType: 'Direct Form', score: 93, skills: ['APIs', 'Distributed Systems', 'JS'], url: 'https://stripe.com/jobs/search' },
    { company: 'Linear', role: 'Frontend Engineer', location: 'Worldwide', workMode: 'Remote', salary: '$90K–$130K', employmentType: 'Full-time', experience: '2–4 yrs', applyType: 'Direct Form', score: 90, skills: ['TypeScript', 'React', 'CSS'], url: 'https://linear.app/careers' },
  ],
};

const COMPANY_CAREERS_MAP = {
  'infosys digital': 'https://www.infosys.com/careers/',
  infosys: 'https://www.infosys.com/careers/',
  razorpay: 'https://razorpay.com/jobs/',
  'zoho corp': 'https://www.zoho.com/careers/',
  zoho: 'https://www.zoho.com/careers/',
  swiggy: 'https://careers.swiggy.com/',
  freshworks: 'https://www.freshworks.com/company/careers/',
  'tcs nextgen': 'https://www.tcs.com/careers',
  tcs: 'https://www.tcs.com/careers',
  cred: 'https://careers.cred.club/',
  meesho: 'https://www.meesho.io/jobs',
  atlassian: 'https://www.atlassian.com/company/careers',
  postman: 'https://www.postman.com/company/careers/',
  browserstack: 'https://www.browserstack.com/careers',
  phonepe: 'https://www.phonepe.com/careers/',
  thoughtworks: 'https://www.thoughtworks.com/careers',
  'deloitte usi': 'https://apply.deloitte.com/',
  deloitte: 'https://apply.deloitte.com/',
  capgemini: 'https://www.capgemini.com/careers/',
  'cal.com': 'https://cal.com/jobs',
  'dub technologies': 'https://dub.co/careers',
  wipro: 'https://careers.wipro.com/',
  'tech mahindra': 'https://careers.techmahindra.com/',
  khatabook: 'https://khatabook.com/careers',
  groww: 'https://groww.in/careers',
  adobe: 'https://careers.adobe.com/',
  stripe: 'https://stripe.com/jobs/search',
  linear: 'https://linear.app/careers',
  accenture: 'https://www.accenture.com/in-en/careers',
  flipkart: 'https://www.flipkartcareers.com/',
  paytm: 'https://jobs.lever.co/paytm',
  myntra: 'https://careers.myntra.com/',
  hcltech: 'https://www.hcltech.com/careers',
  cognizant: 'https://careers.cognizant.com/',
  'ibm india': 'https://www.ibm.com/in-en/careers',
  oracle: 'https://www.oracle.com/in/careers/',
  microsoft: 'https://careers.microsoft.com/',
  amazon: 'https://www.amazon.jobs/',
  salesforce: 'https://careers.salesforce.com/',
  zomato: 'https://www.zomato.com/careers',
  nykaa: 'https://www.nykaa.com/careers',
  juspay: 'https://juspay.in/careers',
  'fractal analytics': 'https://fractal.ai/careers/',
  'mu sigma': 'https://www.mu-sigma.com/careers',
  tigeranalytics: 'https://www.tigeranalytics.com/careers/',
  'tiger analytics': 'https://www.tigeranalytics.com/careers/',
  nvidia: 'https://www.nvidia.com/en-in/about-nvidia/careers/',
  google: 'https://careers.google.com/',
  hashicorp: 'https://www.hashicorp.com/careers',
  datadog: 'https://careers.datadoghq.com/',
  browserstack: 'https://www.browserstack.com/careers',
  uber: 'https://www.uber.com/in/en/careers/',
  dream11: 'https://www.dreamsports.group/careers',
  ola: 'https://www.olacabs.com/careers',
  inmobi: 'https://www.inmobi.com/company/careers/',
  'american express': 'https://www.americanexpress.com/en-us/careers/',
};

const EXTRA_COMPANIES = [
  { company: 'Accenture', role: 'Associate Software Engineer', location: 'Bengaluru', workMode: 'Hybrid', salary: '₹4.5–7 LPA', experience: '0–2 yrs', employmentType: 'Full-time', domainSlug: 'full-stack', skills: ['JavaScript', 'Node.js', 'SQL', 'REST APIs'] },
  { company: 'Flipkart', role: 'SDE I — Frontend', location: 'Bengaluru', workMode: 'Hybrid', salary: '₹16–24 LPA', experience: '1–3 yrs', employmentType: 'Full-time', domainSlug: 'frontend', skills: ['React', 'TypeScript', 'CSS', 'Performance'] },
  { company: 'Paytm', role: 'Software Engineer — Full Stack', location: 'Noida', workMode: 'Hybrid', salary: '₹10–16 LPA', experience: '1–3 yrs', employmentType: 'Full-time', domainSlug: 'full-stack', skills: ['React', 'Node.js', 'MongoDB', 'REST APIs'] },
  { company: 'Myntra', role: 'Frontend Developer (React)', location: 'Bengaluru', workMode: 'Hybrid', salary: '₹14–20 LPA', experience: '1–3 yrs', employmentType: 'Full-time', domainSlug: 'frontend', skills: ['React', 'JavaScript', 'HTML', 'Tailwind CSS'] },
  { company: 'HCLTech', role: 'Graduate Engineer Trainee', location: 'Noida', workMode: 'Hybrid', salary: '₹4–6.5 LPA', experience: '0–1 yrs', employmentType: 'Full-time', domainSlug: 'backend', skills: ['Java', 'SQL', 'REST APIs', 'Git'] },
  { company: 'Cognizant', role: 'Programmer Analyst', location: 'Hyderabad', workMode: 'Hybrid', salary: '₹4.5–7.5 LPA', experience: '0–2 yrs', employmentType: 'Full-time', domainSlug: 'backend', skills: ['Python', 'SQL', 'PostgreSQL', 'REST APIs'] },
  { company: 'IBM India', role: 'Application Developer', location: 'Pune', workMode: 'Hybrid', salary: '₹6–11 LPA', experience: '0–2 yrs', employmentType: 'Full-time', domainSlug: 'full-stack', skills: ['Java', 'React', 'Docker', 'SQL'] },
  { company: 'Oracle', role: 'Associate Applications Developer', location: 'Hyderabad', workMode: 'Hybrid', salary: '₹10–16 LPA', experience: '0–2 yrs', employmentType: 'Full-time', domainSlug: 'backend', skills: ['Java', 'SQL', 'Spring Boot', 'Microservices'] },
  { company: 'Microsoft', role: 'Software Engineer — Web', location: 'Hyderabad', workMode: 'Hybrid', salary: '₹22–35 LPA', experience: '1–3 yrs', employmentType: 'Full-time', domainSlug: 'frontend', skills: ['TypeScript', 'React', 'Accessibility', 'Testing'] },
  { company: 'Amazon', role: 'SDE I', location: 'Bengaluru', workMode: 'On-site', salary: '₹20–32 LPA', experience: '0–2 yrs', employmentType: 'Full-time', domainSlug: 'backend', skills: ['Java', 'AWS', 'System Design', 'SQL'] },
  { company: 'Zomato', role: 'Web Platform Developer', location: 'Gurugram', workMode: 'On-site', salary: '₹15–22 LPA', experience: '1–3 yrs', employmentType: 'Full-time', domainSlug: 'frontend', skills: ['React', 'Next.js', 'TypeScript', 'Performance'] },
  { company: 'Juspay', role: 'Software Development Engineer', location: 'Bengaluru', workMode: 'On-site', salary: '₹14–21 LPA', experience: '0–2 yrs', employmentType: 'Full-time', domainSlug: 'backend', skills: ['Node.js', 'PostgreSQL', 'Redis', 'REST APIs'] },
  // Domain-specific pools so any selected domain matches relevant JDs immediately
  { company: 'Fractal Analytics', role: 'Data Analyst — Python & SQL', location: 'Bengaluru', workMode: 'Hybrid', salary: '₹7–12 LPA', experience: '0–2 yrs', employmentType: 'Full-time', domainSlug: 'data-science', skills: ['Python', 'SQL', 'Pandas', 'Power BI'] },
  { company: 'Tiger Analytics', role: 'Associate Data Scientist', location: 'Chennai', workMode: 'Hybrid', salary: '₹9–15 LPA', experience: '1–3 yrs', employmentType: 'Full-time', domainSlug: 'data-science', skills: ['Python', 'Machine Learning', 'Statistics', 'SQL'] },
  { company: 'Mu Sigma', role: 'Decision Scientist', location: 'Bengaluru', workMode: 'On-site', salary: '₹6–10 LPA', experience: '0–2 yrs', employmentType: 'Full-time', domainSlug: 'data-science', skills: ['SQL', 'Data Analysis', 'Excel', 'Tableau'] },
  { company: 'Datadog', role: 'Cloud DevOps Engineer', location: 'Bengaluru', workMode: 'Remote', salary: '₹18–28 LPA', experience: '1–3 yrs', employmentType: 'Full-time', domainSlug: 'cloud-devops', skills: ['AWS', 'Docker', 'Kubernetes', 'Terraform'] },
  { company: 'HashiCorp', role: 'Site Reliability Engineer', location: 'India', workMode: 'Remote', salary: '₹20–30 LPA', experience: '1–3 yrs', employmentType: 'Full-time', domainSlug: 'cloud-devops', skills: ['Kubernetes', 'Linux', 'CI/CD', 'Monitoring'] },
  { company: 'Wipro', role: 'Cloud Infrastructure Engineer', location: 'Hyderabad', workMode: 'Hybrid', salary: '₹6–10 LPA', experience: '0–2 yrs', employmentType: 'Full-time', domainSlug: 'cloud-devops', skills: ['AWS', 'Linux', 'Bash', 'Docker'] },
  { company: 'BrowserStack', role: 'SDET — Test Automation', location: 'Mumbai', workMode: 'Remote', salary: '₹12–18 LPA', experience: '1–3 yrs', employmentType: 'Full-time', domainSlug: 'qa-automation', skills: ['Playwright', 'Selenium', 'JavaScript', 'CI/CD'] },
  { company: 'Infosys Digital', role: 'QA Automation Engineer', location: 'Pune', workMode: 'Hybrid', salary: '₹5–9 LPA', experience: '0–2 yrs', employmentType: 'Full-time', domainSlug: 'qa-automation', skills: ['Selenium', 'Java', 'Postman', 'REST APIs'] },
  { company: 'Freshworks', role: 'Quality Engineering Associate', location: 'Chennai', workMode: 'Hybrid', salary: '₹7–11 LPA', experience: '0–2 yrs', employmentType: 'Full-time', domainSlug: 'qa-automation', skills: ['Cypress', 'Test Automation', 'SQL', 'Jira'] },
  { company: 'NVIDIA', role: 'AI / ML Software Engineer', location: 'Bengaluru', workMode: 'Hybrid', salary: '₹24–38 LPA', experience: '1–3 yrs', employmentType: 'Full-time', domainSlug: 'ai-ml', skills: ['Python', 'PyTorch', 'Deep Learning', 'NLP'] },
  { company: 'Google', role: 'Applied ML Engineer', location: 'Bengaluru', workMode: 'Hybrid', salary: '₹28–45 LPA', experience: '1–3 yrs', employmentType: 'Full-time', domainSlug: 'ai-ml', skills: ['Python', 'TensorFlow', 'LLMs', 'RAG'] },
  { company: 'InMobi', role: 'Machine Learning Engineer I', location: 'Bengaluru', workMode: 'Hybrid', salary: '₹16–24 LPA', experience: '0–2 yrs', employmentType: 'Full-time', domainSlug: 'ai-ml', skills: ['Python', 'Machine Learning', 'Scikit-learn', 'SQL'] },
  { company: 'Dream11', role: 'Android / React Native Developer', location: 'Mumbai', workMode: 'Hybrid', salary: '₹16–25 LPA', experience: '1–3 yrs', employmentType: 'Full-time', domainSlug: 'mobile', skills: ['React Native', 'Kotlin', 'TypeScript', 'REST APIs'] },
  { company: 'Ola', role: 'Flutter Mobile Engineer', location: 'Bengaluru', workMode: 'On-site', salary: '₹12–18 LPA', experience: '1–3 yrs', employmentType: 'Full-time', domainSlug: 'mobile', skills: ['Flutter', 'Dart', 'Firebase', 'Git'] },
  { company: 'Swiggy', role: 'iOS Developer (Swift)', location: 'Bengaluru', workMode: 'Hybrid', salary: '₹15–23 LPA', experience: '1–3 yrs', employmentType: 'Full-time', domainSlug: 'mobile', skills: ['Swift', 'iOS', 'REST APIs', 'Testing'] },
  { company: 'American Express', role: 'Business Analyst — Product', location: 'Gurugram', workMode: 'Hybrid', salary: '₹11–17 LPA', experience: '0–2 yrs', employmentType: 'Full-time', domainSlug: 'product-analyst', skills: ['SQL', 'Excel', 'Tableau', 'Stakeholder Management'] },
  { company: 'Uber', role: 'Product Analyst I', location: 'Bengaluru', workMode: 'Hybrid', salary: '₹14–22 LPA', experience: '1–3 yrs', employmentType: 'Full-time', domainSlug: 'product-analyst', skills: ['SQL', 'A/B Testing', 'KPIs', 'Python'] },
  { company: 'Nykaa', role: 'Associate Product Analyst', location: 'Mumbai', workMode: 'Hybrid', salary: '₹8–14 LPA', experience: '0–2 yrs', employmentType: 'Full-time', domainSlug: 'product-analyst', skills: ['Excel', 'Data Analysis', 'Power BI', 'Agile'] },
];

const GENERIC_HOMEPAGES = new Set([
  'https://www.naukri.com',
  'https://www.naukri.com/mnjuser/homepage',
  'https://www.linkedin.com',
  'https://www.linkedin.com/jobs',
  'https://in.indeed.com',
  'https://www.indeed.com',
  'https://wellfound.com',
  'https://wellfound.com/jobs',
  'https://www.foundit.in',
  'https://internshala.com',
  'https://internshala.com/jobs',
  'https://www.glassdoor.co.in/job/index.htm',
  'https://www.glassdoor.co.in',
  'https://remoteok.com',
  'https://remoteok.com/api',
  'https://himalayas.app',
  'https://himalayas.app/jobs',
  'https://himalayas.app/jobs/api',
]);

function slugifyForUrl(value = '') {
  return String(value)
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '') || 'jobs';
}

function isGenericPortalUrl(url) {
  if (!url) return true;
  try {
    const u = new URL(String(url).trim());
    if (u.protocol !== 'http:' && u.protocol !== 'https:') return true;
    const normalized = `${u.origin}${u.pathname}`.replace(/\/+$/, '').toLowerCase();
    return GENERIC_HOMEPAGES.has(normalized);
  } catch {
    return true;
  }
}

function resolveCompanyCareersUrl(company = '', role = '', existingUrl = '') {
  if (existingUrl && !isGenericPortalUrl(existingUrl)) {
    return String(existingUrl).trim();
  }
  const key = String(company || '').trim().toLowerCase();
  if (key && COMPANY_CAREERS_MAP[key]) {
    return COMPANY_CAREERS_MAP[key];
  }
  for (const [k, url] of Object.entries(COMPANY_CAREERS_MAP)) {
    if (key && (key.includes(k) || k.includes(key))) {
      return url;
    }
  }
  const q = encodeURIComponent(`${company} ${role} official careers`.trim());
  return `https://www.google.com/search?q=${q}`;
}

function buildPortalJobUrl(portalName = '', company = '', role = '', existingUrl = '') {
  if (existingUrl && !isGenericPortalUrl(existingUrl)) {
    const lowered = String(existingUrl).toLowerCase();
    // Upgrade legacy seed URL that didn't include the company name.
    if (!(portalName === 'Naukri' && lowered === 'https://www.naukri.com/full-stack-developer-jobs-in-bengaluru')) {
      return String(existingUrl).trim();
    }
  }

  const companySlug = slugifyForUrl(company);
  const query = encodeURIComponent(`${company} ${role}`.trim());

  switch (String(portalName || '').trim()) {
    case 'Naukri':
      return `https://www.naukri.com/${companySlug}-jobs?k=${query}`;
    case 'LinkedIn':
      return `https://www.linkedin.com/jobs/search/?keywords=${query}`;
    case 'Indeed':
      return `https://in.indeed.com/jobs?q=${query}`;
    case 'Wellfound':
      return `https://wellfound.com/company/${companySlug}/jobs`;
    case 'Foundit':
      return `https://www.foundit.in/srp/results?query=${query}`;
    case 'Internshala':
      return `https://internshala.com/jobs/keywords-${companySlug}/`;
    case 'Glassdoor':
      return `https://www.glassdoor.co.in/Job/jobs.htm?sc.keyword=${query}`;
    case 'Remote OK':
      return `https://remoteok.com/remote-${companySlug}-jobs`;
    case 'Himalayas':
      return `https://himalayas.app/jobs/companies/${companySlug}`;
    default:
      return resolveCompanyCareersUrl(company, role);
  }
}

function findSeedMeta(portalName = '', company = '', role = '') {
  const cLower = String(company || '').trim().toLowerCase();
  const rLower = String(role || '').trim().toLowerCase();
  const pool = SESSION_JOB_SEEDS[portalName] || [];
  const exact = pool.find((s) => s.company.toLowerCase() === cLower && s.role.toLowerCase() === rLower);
  if (exact) return exact;
  const byCompany = pool.find((s) => s.company.toLowerCase() === cLower);
  if (byCompany) return byCompany;
  return EXTRA_COMPANIES.find((s) => s.company.toLowerCase() === cLower) || null;
}

function backfillExistingRecords() {
  let changed = false;

  for (const job of state.discoveredJobs) {
    const seed = findSeedMeta(job.portal, job.company, job.role);
    const nextUrl = buildPortalJobUrl(job.portal, job.company, job.role, job.url);
    const nextCompanyUrl = resolveCompanyCareersUrl(job.company, job.role, job.companyUrl);

    if (job.url !== nextUrl) {
      job.url = nextUrl;
      changed = true;
    }
    if (job.companyUrl !== nextCompanyUrl) {
      job.companyUrl = nextCompanyUrl;
      changed = true;
    }
    if (typeof job.location === 'string' && job.location.includes('·')) {
      const parts = job.location.split('·').map((s) => s.trim());
      job.location = parts[0] || job.location;
      if (!job.workMode && parts[1]) job.workMode = parts[1];
      changed = true;
    }
    if (seed) {
      if (!job.salary && seed.salary) { job.salary = seed.salary; changed = true; }
      if (!job.workMode && seed.workMode) { job.workMode = seed.workMode; changed = true; }
      if (!job.employmentType && seed.employmentType) { job.employmentType = seed.employmentType; changed = true; }
      if (!job.experience && seed.experience) { job.experience = seed.experience; changed = true; }
    }
  }

  for (const app of state.applications) {
    const partnerMatch = String(app.company || '').match(/Partner\s*#(\d+)/i);
    if (partnerMatch) {
      const idx = Math.max(0, Number(partnerMatch[1]) - 1);
      const pick = EXTRA_COMPANIES[idx % EXTRA_COMPANIES.length];
      app.company = pick.company;
      app.role = pick.role;
      app.location = pick.location;
      app.workMode = pick.workMode;
      app.salary = pick.salary;
      app.employmentType = pick.employmentType;
      app.experience = pick.experience;
      app.url = buildPortalJobUrl(app.platform, pick.company, pick.role);
      app.companyUrl = resolveCompanyCareersUrl(pick.company, pick.role);
      changed = true;
      continue;
    }

    const seed = findSeedMeta(app.platform, app.company, app.role);
    const nextUrl = buildPortalJobUrl(app.platform, app.company, app.role, app.url);
    const nextCompanyUrl = resolveCompanyCareersUrl(app.company, app.role, app.companyUrl);

    if (app.url !== nextUrl) {
      app.url = nextUrl;
      changed = true;
    }
    if (app.companyUrl !== nextCompanyUrl) {
      app.companyUrl = nextCompanyUrl;
      changed = true;
    }
    if (typeof app.location === 'string' && app.location.includes('·')) {
      const parts = app.location.split('·').map((s) => s.trim());
      app.location = parts[0] || app.location;
      if (!app.workMode && parts[1]) app.workMode = parts[1];
      changed = true;
    }
    if (!app.appDate || !app.appTime) {
      const dtParts = String(app.dateTime || '').split('·').map((s) => s.trim());
      if (!app.appDate && (app.date || dtParts[0])) { app.appDate = app.date || dtParts[0]; changed = true; }
      if (!app.appTime && dtParts[1]) { app.appTime = dtParts[1]; changed = true; }
    }
    if (seed) {
      if (!app.salary && seed.salary) { app.salary = seed.salary; changed = true; }
      if (!app.workMode && seed.workMode) { app.workMode = seed.workMode; changed = true; }
      if (!app.employmentType && seed.employmentType) { app.employmentType = seed.employmentType; changed = true; }
      if (!app.experience && seed.experience) { app.experience = seed.experience; changed = true; }
    }
  }

  return changed;
}


function todayKey() {
  return new Date().toISOString().slice(0, 10);
}

function formatDateLabel(date = new Date()) {
  return date.toLocaleDateString('en-US', { month: 'short', day: 'numeric', year: 'numeric' });
}

function formatTimeLabel(date = new Date()) {
  return date.toLocaleTimeString('en-US', { hour: '2-digit', minute: '2-digit' });
}

function formatDateTimeLabel(date = new Date()) {
  return `${formatDateLabel(date)} · ${formatTimeLabel(date)}`;
}

function deriveWorkMode(locationText = '') {
  const s = String(locationText).toLowerCase();
  if (s.includes('remote') || s.includes('worldwide')) return 'Remote';
  if (s.includes('hybrid')) return 'Hybrid';
  if (s.includes('on-site') || s.includes('onsite')) return 'On-site';
  return 'Hybrid';
}

function createInitialState() {
  const portals = {};
  for (const item of PORTAL_CATALOG) {
    portals[item.slug] = {
      ...item,
      selected: item.mode === 'api' || item.slug === 'direct-ats',
      connected: false,
      integrationStatus: 'Not connected',
      accountEmail: '',
      connectionMethod: item.defaultMethod,
      portalUrl: item.defaultUrl,
      hasSessionToken: false,
      sessionFingerprint: '',
      lastVerifiedAt: null,
      lastSyncMessage: item.mode === 'api'
        ? 'Public API ready — click Configure to run live verification.'
        : (item.slug === 'direct-ats'
            ? 'Greenhouse, Lever & Ashby public boards supported.'
            : 'Requires your browser session for guided application (no open server API).'),
    };
  }

  return {
    portals,
    scheduler: {
      enabled: false,
      startTime: '09:00',
      frequency: 'daily',
      maxDailyTarget: 50,
      window: '09:00 – 18:00',
      activeDays: ['Mon', 'Tue', 'Wed', 'Thu', 'Fri'],
      nextRunLabel: 'Not scheduled',
    },
    resumes: [],
    candidateProfile: {
      fullName: '',
      email: '',
      phone: '',
      totalExperience: '',
      skills: [],
      rawText: '',
      sourceFile: '',
      updatedAt: null,
    },
    selectedDomain: 'full-stack',
    customJd: '',
    requireResumeReview: true,
    preferences: {
      saved: false,
      roles: '',
      selectedRoles: [],
      customRoles: '',
      skills: '',
      keywords: '',
      locations: '',
      country: '',
      state: '',
      cities: '',
      workModes: ['Remote', 'Hybrid', 'On-site'],
      remoteOnly: false,
      remoteWorldwide: false,
      jobTypes: ['Full-time', 'Internship'],
      includeInternships: false,
      includeFresher: false,
      experienceLevel: '',
      experienceLevels: [],
      duration: 'any',
      customDuration: '',
      salaryCurrency: 'INR',
      salaryPeriod: 'annual',
      salaryMin: '',
      salaryMax: '',
      expectedSalary: '',
      allowUndisclosedSalary: true,
      excludeCompanies: '',
      excludeIndustries: '',
      excludeKeywords: '',
      excludePreviouslyApplied: true,
      minScore: 0,
      updatedAt: null,
    },
    discoveredJobs: [],
    sourceHealth: {},
    customAtsBoards: [],
    lastDiscoveryAt: null,
    applications: [],
    notifications: [],
    dailyCounters: {
      date: todayKey(),
      scheduledApplied: 0,
      extraApplied: 0,
    },
    duplicatesBlocked: 0,
    backupsCount: 0,
  };
}

let state = createInitialState();

function ensureDailyCountersFresh() {
  const today = todayKey();
  if (!state.dailyCounters || state.dailyCounters.date !== today) {
    state.dailyCounters = {
      date: today,
      scheduledApplied: 0,
      extraApplied: 0,
    };
  }
}

async function loadState() {
  try {
    const raw = await fs.readFile(STATE_FILE, 'utf-8');
    const parsed = JSON.parse(raw);
    const base = createInitialState();
    state = {
      ...base,
      ...parsed,
      portals: { ...base.portals, ...(parsed.portals || {}) },
      scheduler: { ...base.scheduler, ...(parsed.scheduler || {}) },
      preferences: { ...base.preferences, ...(parsed.preferences || {}) },
      resumes: Array.isArray(parsed.resumes) ? parsed.resumes : [],
      candidateProfile: { ...base.candidateProfile, ...(parsed.candidateProfile || {}) },
      selectedDomain: typeof parsed.selectedDomain === 'string' ? parsed.selectedDomain : 'full-stack',
      customJd: typeof parsed.customJd === 'string' ? parsed.customJd : '',
      requireResumeReview: parsed.requireResumeReview !== false,
      discoveredJobs: Array.isArray(parsed.discoveredJobs) ? parsed.discoveredJobs : [],
      sourceHealth: parsed.sourceHealth && typeof parsed.sourceHealth === 'object' ? parsed.sourceHealth : {},
      customAtsBoards: Array.isArray(parsed.customAtsBoards) ? parsed.customAtsBoards : [],
      lastDiscoveryAt: typeof parsed.lastDiscoveryAt === 'string' ? parsed.lastDiscoveryAt : null,
      applications: Array.isArray(parsed.applications) ? parsed.applications : [],
      notifications: Array.isArray(parsed.notifications) ? parsed.notifications : [],
    };
    // Ensure catalog fields stay current for every portal.
    for (const item of PORTAL_CATALOG) {
      const existing = state.portals[item.slug] || {};
      const isApiPortal = item.mode === 'api' || item.slug === 'direct-ats';
      const isNaukri = item.slug === 'naukri';
      // Ensure non-API portals never falsely claim server-side Connected without live API proof.
      const defaultStatus = existing.connected
        ? (isApiPortal ? 'Connected' : 'Authentication required')
        : 'Not connected';
      state.portals[item.slug] = {
        ...item,
        ...existing,
        slug: item.slug,
        name: item.name,
        mode: item.mode,
        modeLabel: item.modeLabel,
        module: item.module,
        connected: isApiPortal ? Boolean(existing.connected) : false,
        integrationStatus: existing.integrationStatus || defaultStatus,
      };
      if (isNaukri) {
        const meta = await getNaukriSessionMetadata();
        state.portals.naukri.sessionMeta = meta;
        const validStates = Object.values(NAUKRI_AUTH_STATES);
        if (!validStates.includes(state.portals.naukri.authState)) {
          state.portals.naukri.authState = state.portals.naukri.accountEmail
            ? NAUKRI_AUTH_STATES.CONFIG_SAVED
            : NAUKRI_AUTH_STATES.NOT_CONNECTED;
        }
        if (state.portals.naukri.authState === NAUKRI_AUTH_STATES.AUTHENTICATED && !meta.hasStoredSession) {
          state.portals.naukri.authState = NAUKRI_AUTH_STATES.SESSION_EXPIRED;
          state.portals.naukri.lastSyncMessage = 'Stored Naukri session is no longer present. Please re-authenticate.';
        }
        state.portals.naukri.connected = state.portals.naukri.authState === NAUKRI_AUTH_STATES.AUTHENTICATED && meta.hasStoredSession;
        state.portals.naukri.integrationStatus = state.portals.naukri.authState;
      }
    }
    ensureDailyCountersFresh();
    if (backfillExistingRecords()) {
      await saveState();
    }
  } catch {
    state = createInitialState();
  }
}

async function saveState() {
  try {
    await fs.mkdir(DATA_DIR, { recursive: true });
    await fs.writeFile(STATE_FILE, JSON.stringify(state, null, 2), 'utf-8');
  } catch (err) {
    console.warn('Could not persist state to disk (running in memory):', err?.message || err);
  }
}

function addNotification(type, title, message) {
  state.notifications.unshift({
    id: `ntf_${crypto.randomUUID().slice(0, 8)}`,
    type,
    title,
    message,
    createdAt: new Date().toISOString(),
    label: formatDateTimeLabel(),
    read: false,
  });
  if (state.notifications.length > 50) {
    state.notifications = state.notifications.slice(0, 50);
  }
}

function computeNextRunLabel(scheduler) {
  if (!scheduler.enabled) return 'Scheduler idle';
  const freqMap = {
    daily: 'Daily',
    twice: 'Every 12h',
    every6h: 'Every 6h',
  };
  const days = scheduler.activeDays?.length ? scheduler.activeDays.join(', ') : 'Weekdays';
  return `${freqMap[scheduler.frequency] || 'Daily'} at ${scheduler.startTime} (${days})`;
}

function sanitizePortal(p) {
  const isApiPortal = p.mode === 'api' || p.slug === 'direct-ats';
  const isNaukri = p.slug === 'naukri';
  const authState = isNaukri
    ? (Object.values(NAUKRI_AUTH_STATES).includes(p.authState)
      ? p.authState
      : (p.accountEmail ? NAUKRI_AUTH_STATES.CONFIG_SAVED : NAUKRI_AUTH_STATES.NOT_CONNECTED))
    : (p.integrationStatus || (p.connected && isApiPortal ? 'Connected' : 'Not connected'));
  const genuinelyConnected = isApiPortal
    ? Boolean(p.connected)
    : (isNaukri ? authState === NAUKRI_AUTH_STATES.AUTHENTICATED : false);
  return {
    slug: p.slug,
    name: p.name,
    mode: p.mode,
    modeLabel: p.modeLabel,
    module: p.module,
    description: p.description,
    selected: Boolean(p.selected),
    connected: genuinelyConnected,
    authState,
    integrationStatus: authState,
    automationBlocked: Boolean(p.automationBlocked),
    blockProvider: p.blockProvider || '',
    blockRef: p.blockRef || '',
    manualInterventionRequired: Boolean(p.manualInterventionRequired),
    lastHttpStatus: Number(p.lastHttpStatus) || 0,
    lastVerificationSteps: Array.isArray(p.lastVerificationSteps) ? p.lastVerificationSteps : [],
    sessionMeta: p.sessionMeta || null,
    supportsLiveApi: isApiPortal,
    accountEmail: p.accountEmail || '',
    connectionMethod: p.connectionMethod || p.defaultMethod,
    portalUrl: p.portalUrl || p.defaultUrl || '',
    hasSessionToken: Boolean(p.hasSessionToken || p.sessionMeta?.hasStoredSession),
    sessionFingerprint: p.sessionFingerprint || p.sessionMeta?.sessionFingerprint || '',
    lastVerifiedAt: p.lastVerifiedAt || null,
    lastSyncMessage: p.lastSyncMessage || '',
  };
}

function computeDashboardMetrics(jobs = [], apps = [], sourceHealth = {}, minScore = 60) {
  const submittedStatuses = new Set(['Submitted', 'Confirmation Verified', 'Interview Scheduled', 'Offer Received']);
  const verifiedStatuses = new Set(['Confirmation Verified', 'Interview Scheduled', 'Offer Received']);
  const relevantJobs = jobs.filter((j) => Number(j.score) >= minScore).length;
  const jobsShortlisted = jobs.filter((j) => Boolean(j.saved)).length
    + apps.filter((a) => a.status === 'Shortlisted' || a.status === 'Matched').length;
  const applicationsPrepared = apps.filter((a) => a.status === 'Prepared' || a.status === 'Ready to Apply').length;
  const applicationsAwaitingApproval = apps.filter((a) => a.status === 'Awaiting Approval' || a.status === 'Pending' || a.status === 'Under Review').length;
  const applicationsManualAction = apps.filter((a) => a.status === 'Manual Action Required' || a.status === 'Awaiting Manual Action').length;
  const applicationsSubmitted = apps.filter((a) => submittedStatuses.has(a.status)).length;
  const applicationsVerified = apps.filter((a) => verifiedStatuses.has(a.status)).length;
  const applicationsLegacyUnverified = apps.filter((a) => a.status === 'Applied').length;
  const applicationsFailed = apps.filter((a) => a.status === 'Failed').length;
  const applicationsAlreadyApplied = apps.filter((a) => a.status === 'Already Applied').length;
  const interviewsReceived = apps.filter((a) => a.status === 'Interview Scheduled' || a.status === 'Offer Received').length;
  const liveConnectedSources = Object.values(sourceHealth || {}).filter((s) => s && s.ok).length;
  return {
    totalJobsDiscovered: jobs.length,
    liveJobsDiscovered: jobs.filter((j) => j.isLive).length,
    relevantJobs,
    jobsShortlisted,
    applicationsPrepared,
    applicationsAwaitingApproval,
    applicationsManualAction,
    applicationsSubmitted,
    applicationsVerified,
    applicationsLegacyUnverified,
    applicationsFailed,
    applicationsAlreadyApplied,
    interviewsReceived,
    liveConnectedSources,
  };
}

function getSanitizedState() {
  ensureDailyCountersFresh();
  const portalsList = PORTAL_CATALOG.map((c) => sanitizePortal(state.portals[c.slug]));
  const connectedCount = portalsList.filter((p) => p.connected).length;
  const selectedCount = portalsList.filter((p) => p.selected).length;
  const unreadNotifications = state.notifications.filter((n) => !n.read).length;

  const activeDomain = state.selectedDomain || 'full-stack';
  const profileSkills = Array.isArray(state.candidateProfile?.skills) ? state.candidateProfile.skills : [];
  const enrichedJobs = state.discoveredJobs.map((j) => {
    const sim = computeJdSimilarity(j, {
      domainSlug: activeDomain,
      resumeSkills: profileSkills,
      customJd: state.customJd || '',
    });
    const rel = j.isLive
      ? computeRealRelevanceScore(j, { preferences: state.preferences, profile: state.candidateProfile })
      : { score: Number(j.score) || 0, reasons: [] };
    return {
      ...j,
      score: j.isLive ? rel.score : (Number(j.score) || 0),
      matchReasons: rel.reasons,
      domainSlug: j.domainSlug || sim.domainSlug,
      domainName: sim.domainName,
      jdMatchScore: sim.jdMatchScore,
      matchedSkills: sim.matchedSkills,
    };
  });

  const safeResumes = state.resumes.map((r) => ({
    ...r,
    appsUsed: state.applications.filter((a) => a.resumeUsed === r.name).length,
  }));

  const domainReadiness = computeDomainReadinessList();
  const minPrefScore = Number(state.preferences?.minScore ?? 60);
  const metrics = computeDashboardMetrics(enrichedJobs, state.applications, state.sourceHealth, minPrefScore);

  return {
    portals: portalsList,
    connectedCount,
    selectedCount,
    metrics,
    sourceHealth: state.sourceHealth || {},
    customAtsBoards: Array.isArray(state.customAtsBoards) ? state.customAtsBoards : [],
    lastDiscoveryAt: state.lastDiscoveryAt || null,
    scheduler: {
      ...state.scheduler,
      nextRunLabel: computeNextRunLabel(state.scheduler),
    },
    domains: DOMAIN_CATALOG,
    domainReadiness,
    selectedDomain: activeDomain,
    customJd: state.customJd || '',
    requireResumeReview: state.requireResumeReview !== false,
    candidateProfile: {
      fullName: state.candidateProfile?.fullName || '',
      email: state.candidateProfile?.email || '',
      phone: state.candidateProfile?.phone || '',
      totalExperience: state.candidateProfile?.totalExperience || '',
      skills: profileSkills,
      rawText: state.candidateProfile?.rawText || '',
      sourceFile: state.candidateProfile?.sourceFile || '',
      updatedAt: state.candidateProfile?.updatedAt || null,
    },
    resumes: safeResumes,
    preferences: state.preferences,
    discoveredJobs: enrichedJobs,
    applications: state.applications,
    notifications: state.notifications,
    unreadNotifications,
    dailyCounters: {
      ...state.dailyCounters,
      totalToday: state.dailyCounters.scheduledApplied + state.dailyCounters.extraApplied,
    },
    duplicatesBlocked: Number(state.duplicatesBlocked) || 0,
    backupsCount: Number(state.backupsCount) || 0,
  };
}

const SCORE_THRESHOLD = 80;

function computeCombinedDomainScore(atsScore, jdMatchScore) {
  return Math.round((Number(atsScore) || 0) * 0.5 + (Number(jdMatchScore) || 0) * 0.5);
}

function computeDomainReadinessList(customRawText, customJdOverride) {
  const rawText = typeof customRawText === 'string' && customRawText.trim()
    ? customRawText
    : (state.candidateProfile?.rawText || state.resumes.find((r) => r.rawText)?.rawText || '');
  const jdText = typeof customJdOverride === 'string' ? customJdOverride : (state.customJd || '');
  const hasResumeText = Boolean(rawText && rawText.trim().length > 20) || (Array.isArray(state.candidateProfile?.skills) && state.candidateProfile.skills.length > 0);

  return DOMAIN_CATALOG.map((d) => {
    const existingUpdated = state.resumes.find((r) => (r.kind === 'updated' || r.kind === 'tailored') && r.domainSlug === d.slug);
    let atsScore = 0;
    let jdMatchScore = 0;
    let matchedCount = 0;
    let missingKeywords = d.coreKeywords.slice(0, 6);

    if (hasResumeText) {
      const preview = buildAtsTailoredResume({
        rawText,
        profile: state.candidateProfile,
        domainSlug: d.slug,
        customJd: jdText,
        existingResumeName: state.candidateProfile?.sourceFile || 'Resume',
        versionNumber: 1,
      });
      atsScore = preview.atsScore;
      jdMatchScore = preview.jdMatchScore;
      matchedCount = (preview.matchedKeywords || []).length;
      missingKeywords = (preview.missingKeywords || []).slice(0, 6);
    }

    const domainScore = computeCombinedDomainScore(atsScore, jdMatchScore);
    const needsUpgrade = domainScore < SCORE_THRESHOLD || atsScore < SCORE_THRESHOLD || jdMatchScore < SCORE_THRESHOLD;

    return {
      slug: d.slug,
      name: d.name,
      targetRole: d.targetRole,
      atsScore,
      jdMatchScore,
      domainScore,
      needsUpgrade,
      hasUpdatedResume: Boolean(existingUpdated),
      latestResumeId: existingUpdated?.id || null,
      latestResumeName: existingUpdated?.name || null,
      matchedCount,
      missingKeywords,
    };
  });
}

function getSafePdfFilePath(storageKey) {
  const base = path.basename(String(storageKey || ''));
  if (!/^[a-zA-Z0-9_-]+\.pdf$/.test(base)) return null;
  return path.join(UPDATED_PDF_DIR, base);
}

async function saveResumePdfToDisk(entry) {
  await fs.mkdir(UPDATED_PDF_DIR, { recursive: true });
  const pdfBuffer = await generateAtsPdfBuffer(entry);
  const safeKey = `${String(entry.id || `res_${crypto.randomUUID().slice(0, 8)}`).replace(/[^a-zA-Z0-9_-]/g, '_')}.pdf`;
  const targetPath = getSafePdfFilePath(safeKey);
  if (!targetPath) throw new Error('Invalid PDF storage key.');
  await fs.writeFile(targetPath, pdfBuffer);
  const cleanDisplayName = String(entry.name || 'ATS_Resume').replace(/\.(docx|txt|md|pdf)$/i, '').replace(/[^a-zA-Z0-9._-]/g, '_') + '.pdf';
  entry.pdfStorageKey = safeKey;
  entry.pdfFileName = cleanDisplayName;
  entry.pdfSize = pdfBuffer.length;
  entry.pdfGeneratedAt = new Date().toISOString();
  entry.pdfReady = true;
  return pdfBuffer;
}

async function ensureResumePdfBuffer(entry) {
  const existingPath = getSafePdfFilePath(entry.pdfStorageKey);
  if (existingPath) {
    try {
      const buf = await fs.readFile(existingPath);
      if (buf.length > 0 && buf.slice(0, 4).toString('ascii') === '%PDF') {
        return buf;
      }
    } catch {
      // Regenerate below if missing or unreadable
    }
  }
  return saveResumePdfToDisk(entry);
}

async function removeResumePdfFromDisk(entry) {
  const existingPath = getSafePdfFilePath(entry?.pdfStorageKey);
  if (!existingPath) return;
  try {
    await fs.unlink(existingPath);
  } catch {
    // Ignore if already removed
  }
}

async function createUpdatedDomainResume({ domainSlug, rawText, customJd, sourceResume, requireReview, threshold = SCORE_THRESHOLD, triggerLabel = 'Auto-Upgrade (< 80)', force = false }) {
  const domain = getDomainBySlug(domainSlug);
  const existingForDomain = state.resumes.filter((r) => (r.kind === 'updated' || r.kind === 'tailored') && r.domainSlug === domain.slug);
  const versionNumber = existingForDomain.length + 1;

  // Baseline evaluation before tailoring
  const tailored = buildAtsTailoredResume({
    rawText,
    profile: state.candidateProfile,
    domainSlug: domain.slug,
    customJd,
    existingResumeName: sourceResume?.name || state.candidateProfile?.sourceFile || 'Resume',
    versionNumber,
  });

  const combinedScore = computeCombinedDomainScore(tailored.atsScore, tailored.jdMatchScore);
  const isUnderThreshold = combinedScore < threshold || tailored.atsScore < threshold || tailored.jdMatchScore < threshold;
  if (!force && !isUnderThreshold) {
    return null;
  }

  // Generate clean PDF filename for the Updated Resumes vault
  const upgradedPdfName = tailored.name.replace(/\.(docx|pdf|txt)$/i, '') + '_Updated.pdf';
  const previousScore = sourceResume?.domainScore
    ?? (sourceResume ? computeCombinedDomainScore(sourceResume.atsScore, sourceResume.jdMatchScore) : Math.max(0, combinedScore - 10));

  const reasonParts = [];
  if (combinedScore < threshold) reasonParts.push(`Domain Score ${combinedScore}/100 < ${threshold}`);
  if (tailored.atsScore < threshold) reasonParts.push(`ATS ${tailored.atsScore}/100 < ${threshold}`);
  if (tailored.jdMatchScore < threshold) reasonParts.push(`JD Match ${tailored.jdMatchScore}% < ${threshold}%`);
  const upgradeReason = reasonParts.length > 0
    ? `${triggerLabel}: ${reasonParts.join(' · ')}`
    : `Generated on demand for ${domain.name}`;

  const entry = {
    id: `res_${crypto.randomUUID().slice(0, 8)}`,
    name: upgradedPdfName,
    format: 'PDF',
    kind: 'updated',
    autoUpgraded: isUnderThreshold,
    upgradeReason,
    previousScore,
    domainScore: combinedScore,
    targetThreshold: threshold,
    sourceResumeId: sourceResume?.id || null,
    size: Buffer.byteLength(tailored.atsText, 'utf-8'),
    domainSlug: domain.slug,
    domainName: domain.name,
    targetRole: domain.targetRole,
    approvalStatus: requireReview ? 'Pending Review' : 'Approved',
    atsScore: tailored.atsScore,
    jdMatchScore: tailored.jdMatchScore,
    matchedKeywords: tailored.matchedKeywords,
    missingKeywords: tailored.missingKeywords,
    suggestions: tailored.suggestions,
    atsChecks: tailored.atsChecks,
    summaryText: tailored.summaryText,
    sections: tailored.sections,
    atsText: tailored.atsText,
    customJdSnippet: (customJd || '').slice(0, 300),
    uploadedAt: new Date().toISOString(),
    label: formatDateLabel(),
    primary: !requireReview,
    appsUsed: 0,
  };

  await saveResumePdfToDisk(entry);

  if (!requireReview) {
    for (const r of state.resumes) r.primary = false;
  }
  state.resumes.unshift(entry);
  return entry;
}

function maskEmail(email) {
  if (!email) return '';
  return String(email).trim().slice(0, 120);
}

function isValidUrl(value) {
  if (!value) return true;
  try {
    const u = new URL(value);
    return u.protocol === 'https:' || u.protocol === 'http:';
  } catch {
    return false;
  }
}

async function fetchJsonWithTimeout(url, timeoutMs = 4500) {
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), timeoutMs);
  try {
    const resp = await fetch(url, {
      signal: controller.signal,
      headers: { 'User-Agent': 'AI-JobApply-Automation/1.0' },
    });
    if (!resp.ok) {
      throw new Error(`HTTP ${resp.status}`);
    }
    return await resp.json();
  } finally {
    clearTimeout(timer);
  }
}

function scoreJobAgainstPreferences(job, minScore) {
  let score = Number(job.score) || 78;
  const prefRoles = (state.preferences?.roles || '').toLowerCase();
  const prefLocations = (state.preferences?.locations || '').toLowerCase();
  if (prefRoles) {
    const tokens = prefRoles.split(/[,/]+/).map((t) => t.trim()).filter(Boolean);
    if (tokens.some((t) => job.role.toLowerCase().includes(t))) score = Math.min(99, score + 8);
  }
  if (prefLocations) {
    const tokens = prefLocations.split(/[,/]+/).map((t) => t.trim()).filter(Boolean);
    if (tokens.some((t) => job.location.toLowerCase().includes(t))) score = Math.min(99, score + 5);
  }
  return Math.max(minScore ? Math.min(score, 99) : 50, Math.min(99, score));
}

async function discoverJobsForPortals(portalNames = [], minScore = 0) {
  const existingKeys = new Set(
    state.discoveredJobs.map((j) => `${j.company.toLowerCase()}::${j.role.toLowerCase()}`)
  );
  const appliedKeys = new Set(
    state.applications.map((a) => `${a.company.toLowerCase()}::${a.role.toLowerCase()}`)
  );

  // Map requested portal names to live API sources + report explicit reasons for browser-restricted portals.
  const restrictedNotes = {};
  const liveRequested = [];
  const wantsAllLive = portalNames.length === 0;
  for (const name of portalNames) {
    const lower = String(name || '').toLowerCase();
    if (['remote ok', 'remote-ok', 'himalayas', 'arbeitnow', 'jobicy', 'greenhouse', 'lever', 'ashby', 'other supported ats', 'direct-ats'].includes(lower)) {
      liveRequested.push(name);
    } else if (['naukri', 'linkedin', 'indeed', 'foundit', 'internshala', 'wellfound', 'glassdoor'].includes(lower)) {
      restrictedNotes[lower] = {
        name,
        status: lower === 'glassdoor' ? 'Integration unavailable' : 'Authentication required',
        ok: false,
        count: 0,
        checkedAt: new Date().toISOString(),
        message: `${name} does not provide an open public API for server-side discovery. Use your logged-in browser for ${name} applications; live jobs were fetched from permitted APIs instead.`,
      };
    }
  }

  // Always fetch live public APIs when scanning so the user gets real jobs instead of 0.
  const sourcesToFetch = wantsAllLive || liveRequested.length === 0
    ? []
    : [...new Set([...liveRequested, 'remote-ok', 'himalayas', 'greenhouse', 'lever', 'ashby', 'arbeitnow', 'jobicy'])];

  const liveResult = await fetchLiveJobs({
    requestedSources: sourcesToFetch,
    customBoardUrls: state.customAtsBoards || [],
    maxPerSource: 25,
    maxPerBoard: 8,
  });

  // Update real sourceHealth map and portal statuses strictly from HTTP verification.
  state.sourceHealth = {
    ...(state.sourceHealth || {}),
    ...liveResult.sourceHealth,
    ...restrictedNotes,
  };
  for (const slug of ['remote-ok', 'himalayas']) {
    if (liveResult.sourceHealth[slug] && state.portals[slug]) {
      const h = liveResult.sourceHealth[slug];
      state.portals[slug].connected = Boolean(h.ok);
      state.portals[slug].integrationStatus = h.status;
      state.portals[slug].lastVerifiedAt = h.checkedAt;
      state.portals[slug].lastSyncMessage = h.message;
    }
  }
  const atsOk = [liveResult.sourceHealth.greenhouse, liveResult.sourceHealth.lever, liveResult.sourceHealth.ashby].some((s) => s?.ok);
  if (state.portals['direct-ats']) {
    const atsCount = (liveResult.sourceHealth.greenhouse?.count || 0) + (liveResult.sourceHealth.lever?.count || 0) + (liveResult.sourceHealth.ashby?.count || 0);
    state.portals['direct-ats'].connected = atsOk;
    state.portals['direct-ats'].integrationStatus = atsOk ? 'Connected' : 'Error';
    state.portals['direct-ats'].lastVerifiedAt = new Date().toISOString();
    state.portals['direct-ats'].lastSyncMessage = atsOk
      ? `Verified Greenhouse, Lever & Ashby boards (${atsCount} live postings).`
      : 'ATS API check failed.';
  }

  let duplicatesRemoved = liveResult.duplicatesSkipped || 0;
  let matchedCount = 0;
  const newlyAdded = [];
  for (const rawJob of liveResult.jobs) {
    const key = `${rawJob.company.toLowerCase()}::${rawJob.role.toLowerCase()}`;
    if (existingKeys.has(key) || appliedKeys.has(key)) {
      duplicatesRemoved++;
      continue;
    }
    const rel = computeRealRelevanceScore(rawJob, { preferences: state.preferences, profile: state.candidateProfile });
    const job = {
      ...rawJob,
      score: rel.score,
      matchReasons: rel.reasons,
      domainSlug: classifyJobDomain(rawJob),
    };
    existingKeys.add(key);
    newlyAdded.push(job);
    if (job.score >= minScore) {
      matchedCount++;
    }
  }

  state.duplicatesBlocked = (Number(state.duplicatesBlocked) || 0) + duplicatesRemoved;
  state.lastDiscoveryAt = new Date().toISOString();

  // Keep live jobs at the top (cap at 350 real records), preserving bookmarked jobs.
  const combined = [...newlyAdded, ...state.discoveredJobs];
  const savedOnes = combined.filter((j) => j.saved);
  const savedIds = new Set(savedOnes.map((j) => j.id));
  const rest = combined.filter((j) => !savedIds.has(j.id))
    .sort((a, b) => (Number(b.isLive) - Number(a.isLive)) || (b.score - a.score));
  state.discoveredJobs = [...savedOnes, ...rest].slice(0, 350);

  const failedSources = Object.values(liveResult.sourceHealth)
    .filter((s) => s && !s.ok)
    .map((s) => ({ name: s.name, status: s.status, message: s.message || 'Request failed' }));

  const sourceStats = {
    liveApi: newlyAdded.length,
    matchedCount,
    sourcesSucceeded: Object.values(liveResult.sourceHealth).filter((s) => s.ok).length,
    sourcesFailed: failedSources.length,
    restrictedPortals: Object.keys(restrictedNotes).length,
  };
  return {
    newlyAdded,
    matchedCount,
    totalLiveFetched: liveResult.jobs.length,
    duplicatesRemoved,
    sourceStats,
    failedSources,
    sourceHealth: state.sourceHealth,
    portalNotes: Object.values(restrictedNotes).map((n) => n.message),
  };
}

function escapeCsvCell(value) {
  const str = String(value ?? '');
  const safe = /^[=+\-@\t\r]/.test(str) ? `'${str}` : str;
  return `"${safe.replace(/"/g, '""')}"`;
}

app.use(express.json({ limit: '15mb' }));
app.use(express.static(PUBLIC_DIR));

// --- API Routes ---

app.get('/api/state', (_req, res) => {
  res.json(getSanitizedState());
});

app.post('/api/portals/selection', async (req, res) => {
  const selectedSlugs = Array.isArray(req.body?.selectedSlugs) ? req.body.selectedSlugs : [];
  const selectedSet = new Set(selectedSlugs.map((s) => String(s).toLowerCase()));
  for (const item of PORTAL_CATALOG) {
    state.portals[item.slug].selected = selectedSet.has(item.slug) || selectedSet.has(item.name.toLowerCase());
  }
  await saveState();
  res.json({ ok: true, state: getSanitizedState() });
});

app.post('/api/portals/:slug/connect', async (req, res) => {
  const slug = String(req.params.slug || '').toLowerCase();
  const portal = state.portals[slug];
  if (!portal) {
    res.status(404).json({ error: 'Unknown job portal.' });
    return;
  }

  const accountEmail = maskEmail(req.body?.accountEmail);
  const connectionMethod = String(req.body?.connectionMethod || portal.defaultMethod || 'browser_session').trim();
  const portalUrl = String(req.body?.portalUrl || portal.defaultUrl || '').trim();
  const autoSelect = req.body?.autoSelect !== false;

  if (portalUrl && !isValidUrl(portalUrl)) {
    res.status(400).json({ error: 'Please provide a valid http(s) portal URL.' });
    return;
  }

  const steps = [{ step: 'Connector initialized', detail: portal.module }];
  const isApiPortal = portal.mode === 'api' || slug === 'direct-ats';

  if (isApiPortal) {
    const probe = await probeLiveSource(slug, slug === 'direct-ats' ? portalUrl : '');
    portal.lastVerifiedAt = new Date().toISOString();
    portal.portalUrl = portalUrl || portal.defaultUrl;
    portal.accountEmail = slug === 'direct-ats' && portalUrl ? portalUrl : 'Public API';
    portal.connectionMethod = 'public_api';

    if (!probe.ok) {
      portal.connected = false;
      portal.integrationStatus = 'Error';
      portal.lastSyncMessage = probe.message;
      steps.push({ step: 'Live handshake failed', detail: probe.message });
      await saveState();
      res.status(502).json({
        ok: false,
        error: probe.message,
        portal: sanitizePortal(portal),
        steps,
        state: getSanitizedState(),
      });
      return;
    }

    if (slug === 'direct-ats' && portalUrl) {
      if (!Array.isArray(state.customAtsBoards)) state.customAtsBoards = [];
      if (!state.customAtsBoards.includes(portalUrl)) state.customAtsBoards.push(portalUrl);
    }

    portal.connected = true;
    portal.integrationStatus = 'Connected';
    portal.selected = autoSelect ? true : portal.selected;
    portal.lastSyncMessage = probe.message;
    steps.push({ step: 'Live API handshake verified', detail: `${probe.httpStatus} OK · ${probe.latencyMs}ms · ${probe.count} postings` });

    const warmResult = await discoverJobsForPortals([portal.name], 0);
    addNotification('success', `${portal.name} verified & connected`, `${probe.message} Added ${warmResult.newlyAdded.length} new live job(s).`);
    await saveState();
    res.json({
      ok: true,
      portal: sanitizePortal(portal),
      steps,
      discoveredCount: warmResult.newlyAdded.length,
      state: getSanitizedState(),
    });
    return;
  }

  // Non-API portals (Naukri, LinkedIn, Indeed, Foundit, Internshala, Wellfound, Glassdoor):
  // Saving email/profile URL NEVER marks the account Authenticated or Connected!
  portal.selected = autoSelect ? true : portal.selected;
  portal.accountEmail = accountEmail || portal.accountEmail || '';
  portal.connectionMethod = connectionMethod;
  portal.portalUrl = portalUrl || portal.defaultUrl;
  portal.lastVerifiedAt = new Date().toISOString();

  if (slug === 'naukri') {
    const hasExistingSession = Boolean((await getNaukriSessionMetadata()).hasStoredSession);
    const hasConfig = Boolean(portal.accountEmail || portal.portalUrl);
    if (portal.authState !== NAUKRI_AUTH_STATES.AUTHENTICATED || !hasExistingSession) {
      portal.connected = false;
      portal.authState = hasConfig ? NAUKRI_AUTH_STATES.CONFIG_SAVED : NAUKRI_AUTH_STATES.NOT_CONNECTED;
      portal.integrationStatus = portal.authState;
    }
    portal.lastSyncMessage = hasExistingSession
      ? `Saved configuration for ${portal.accountEmail || 'Naukri'}. Click Re-verify to check your encrypted session.`
      : `Configuration saved for ${portal.accountEmail || 'Naukri'} — NOT authenticated yet. Click Start Browser Login or import an authorized session.`;
    steps.push({ step: 'Configuration saved (not authenticated)', detail: portal.lastSyncMessage });
    addNotification('info', `Naukri: ${portal.authState}`, portal.lastSyncMessage);
    await saveState();
    res.json({
      ok: true,
      guidedOnly: true,
      portal: sanitizePortal(portal),
      steps,
      discoveredCount: 0,
      loginUrl: NAUKRI_URLS.LOGIN,
      state: getSanitizedState(),
    });
    return;
  }

  portal.connected = false;
  if (slug === 'glassdoor') {
    portal.integrationStatus = 'Integration unavailable';
    portal.lastSyncMessage = 'Glassdoor blocks automated server access. Open listings directly in your browser for manual application.';
  } else {
    portal.integrationStatus = 'Authentication required';
    portal.lastSyncMessage = `Saved ${portal.accountEmail || portal.name} for guided browser apply. Server cannot verify your ${portal.name} login or bypass OTP/CAPTCHA.`;
  }
  steps.push({ step: 'Guided workflow configured', detail: portal.lastSyncMessage });

  addNotification('warning', `${portal.name}: ${portal.integrationStatus}`, portal.lastSyncMessage);
  await saveState();
  res.json({
    ok: true,
    guidedOnly: true,
    portal: sanitizePortal(portal),
    steps,
    discoveredCount: 0,
    state: getSanitizedState(),
  });
});

// Dedicated Naukri Authorized Browser Authentication Flow (never stores passwords or bypasses OTP/CAPTCHA)
app.post('/api/portals/naukri/start-auth', async (_req, res) => {
  const portal = state.portals.naukri;
  if (!portal) {
    res.status(404).json({ error: 'Naukri portal not configured.' });
    return;
  }
  const runtime = await getBrowserRuntimeStatus();
  portal.authState = NAUKRI_AUTH_STATES.AUTH_PENDING;
  portal.integrationStatus = NAUKRI_AUTH_STATES.AUTH_PENDING;
  portal.connected = false;
  portal.authPendingSince = new Date().toISOString();

  // Perform a real Playwright probe so the user gets honest server reachability / Akamai block feedback immediately.
  const probe = await verifyNaukriSession({ targetUrl: NAUKRI_URLS.HOMEPAGE, hasConfig: Boolean(portal.accountEmail) });
  portal.lastVerifiedAt = probe.checkedAt;
  portal.lastHttpStatus = probe.httpStatus || 0;
  portal.automationBlocked = Boolean(probe.automationBlocked);
  portal.blockProvider = probe.blockProvider || '';
  portal.blockRef = probe.blockRef || '';
  portal.manualInterventionRequired = Boolean(probe.manualInterventionRequired);
  portal.lastVerificationSteps = probe.steps || [];

  // Stay in Authentication Pending if reachable (user needs to complete login + OTP/CAPTCHA);
  // transition to Authentication Failed if Akamai WAF blocked this server outright.
  if (probe.automationBlocked) {
    portal.authState = NAUKRI_AUTH_STATES.AUTH_FAILED;
    portal.integrationStatus = NAUKRI_AUTH_STATES.AUTH_FAILED;
    portal.lastSyncMessage = probe.message;
  } else if (probe.ok) {
    portal.authState = NAUKRI_AUTH_STATES.AUTHENTICATED;
    portal.integrationStatus = NAUKRI_AUTH_STATES.AUTHENTICATED;
    portal.connected = true;
    portal.lastSyncMessage = probe.message;
  } else {
    portal.authState = NAUKRI_AUTH_STATES.AUTH_PENDING;
    portal.integrationStatus = NAUKRI_AUTH_STATES.AUTH_PENDING;
    portal.lastSyncMessage = 'Complete manual login + OTP/CAPTCHA in the opened Naukri browser tab, then import your session cookies (or run the Local Browser Helper) and click Re-verify.';
  }

  addNotification(
    probe.automationBlocked ? 'warning' : (probe.ok ? 'success' : 'info'),
    `Naukri: ${portal.authState}`,
    portal.lastSyncMessage
  );
  await saveState();
  res.json({
    ok: true,
    loginUrl: NAUKRI_URLS.LOGIN,
    runtime,
    probe,
    portal: sanitizePortal(portal),
    state: getSanitizedState(),
  });
});

app.post('/api/portals/naukri/session', async (req, res) => {
  const portal = state.portals.naukri;
  if (!portal) {
    res.status(404).json({ error: 'Naukri portal not configured.' });
    return;
  }
  const rawCookies = req.body?.cookies ?? req.body?.cookieHeader ?? '';
  const parsed = parseAuthorizedCookies(rawCookies);
  if (!parsed.ok) {
    res.status(400).json({ error: parsed.error });
    return;
  }

  // Encrypt cookies at rest (AES-256-GCM) — never store passwords or echo cookie values back.
  const meta = await saveEncryptedNaukriSession(parsed.cookies, parsed.metadata);
  portal.sessionMeta = { hasStoredSession: true, ...meta };
  portal.hasSessionToken = true;
  portal.sessionFingerprint = meta.sessionFingerprint;

  if (parsed.metadata.allExpired || parsed.metadata.anyAuthExpired) {
    portal.connected = false;
    portal.authState = NAUKRI_AUTH_STATES.SESSION_EXPIRED;
    portal.integrationStatus = NAUKRI_AUTH_STATES.SESSION_EXPIRED;
    portal.lastVerifiedAt = new Date().toISOString();
    portal.lastSyncMessage = 'Imported Naukri session cookies are already expired. Please log in again in your browser and export fresh cookies.';
    portal.lastVerificationSteps = [{ step: 'Cookie expiry check', ok: false, detail: portal.lastSyncMessage }];
    addNotification('warning', 'Naukri: Session Expired', portal.lastSyncMessage);
    await saveState();
    res.json({
      ok: false,
      portal: sanitizePortal(portal),
      sessionMeta: portal.sessionMeta,
      state: getSanitizedState(),
    });
    return;
  }

  // Immediately run GENUINE verification instead of trusting imported cookies blindly!
  const verify = await verifyNaukriSession({ targetUrl: NAUKRI_URLS.HOMEPAGE, hasConfig: true });
  portal.connected = verify.ok;
  portal.authState = verify.authState;
  portal.integrationStatus = verify.authState;
  portal.automationBlocked = Boolean(verify.automationBlocked);
  portal.blockProvider = verify.blockProvider || '';
  portal.blockRef = verify.blockRef || '';
  portal.manualInterventionRequired = Boolean(verify.manualInterventionRequired);
  portal.lastHttpStatus = verify.httpStatus || 0;
  portal.lastVerifiedAt = verify.checkedAt;
  portal.lastVerificationSteps = verify.steps || [];
  portal.lastSyncMessage = verify.message;

  addNotification(
    verify.ok ? 'success' : 'warning',
    `Naukri: ${verify.authState}`,
    verify.message
  );
  await saveState();
  res.json({
    ok: verify.ok,
    portal: sanitizePortal(portal),
    verify,
    sessionMeta: portal.sessionMeta,
    state: getSanitizedState(),
  });
});

app.get('/api/portals/naukri/helper-script', (_req, res) => {
  const script = generateLocalNaukriHelperScript();
  res.setHeader('Content-Type', 'application/javascript; charset=utf-8');
  res.setHeader('Content-Disposition', 'attachment; filename="naukri-login-helper.mjs"');
  res.setHeader('X-Content-Type-Options', 'nosniff');
  res.send(script);
});

app.post('/api/portals/naukri/search', async (req, res) => {
  const portal = state.portals.naukri;
  const keywords = String(req.body?.keywords || state.preferences?.roles || 'software engineer').trim().slice(0, 120);
  const location = String(req.body?.location || state.preferences?.cities || '').trim().slice(0, 80);
  const result = await searchNaukriJobsReal({ keywords, location });
  if (portal) {
    portal.authState = result.authState;
    portal.integrationStatus = result.authState;
    portal.connected = result.authState === NAUKRI_AUTH_STATES.AUTHENTICATED;
    portal.automationBlocked = Boolean(result.automationBlocked);
    portal.blockRef = result.blockRef || portal.blockRef || '';
    portal.lastVerifiedAt = new Date().toISOString();
    if (!result.ok && result.error) portal.lastSyncMessage = result.error;
    await saveState();
  }
  if (!result.ok) {
    res.status(result.automationBlocked ? 403 : 401).json({
      ok: false,
      authState: result.authState,
      automationBlocked: Boolean(result.automationBlocked),
      blockRef: result.blockRef || '',
      error: result.error,
      jobs: [],
      manualSearchUrl: `https://www.naukri.com/${keywords.toLowerCase().replace(/[^a-z0-9]+/g, '-')}-jobs`,
      state: getSanitizedState(),
    });
    return;
  }
  res.json({ ok: true, ...result, state: getSanitizedState() });
});

app.post('/api/portals/:slug/verify', async (req, res) => {
  const slug = String(req.params.slug || '').toLowerCase();
  const portal = state.portals[slug];
  if (!portal) {
    res.status(404).json({ error: 'Unknown portal.' });
    return;
  }

  if (slug === 'naukri') {
    const hasConfig = Boolean(portal.accountEmail || portal.portalUrl);
    const meta = await getNaukriSessionMetadata();
    portal.sessionMeta = meta;
    const probe = await verifyNaukriSession({ targetUrl: NAUKRI_URLS.HOMEPAGE, hasConfig });
    portal.connected = probe.ok;
    portal.authState = probe.authState;
    portal.integrationStatus = probe.authState;
    portal.automationBlocked = Boolean(probe.automationBlocked);
    portal.blockProvider = probe.blockProvider || '';
    portal.blockRef = probe.blockRef || '';
    portal.manualInterventionRequired = Boolean(probe.manualInterventionRequired);
    portal.lastHttpStatus = probe.httpStatus || 0;
    portal.lastVerifiedAt = probe.checkedAt;
    portal.lastVerificationSteps = probe.steps || [];
    portal.lastSyncMessage = probe.message;

    addNotification(
      probe.ok ? 'success' : (probe.authState === NAUKRI_AUTH_STATES.SESSION_EXPIRED ? 'warning' : 'error'),
      `Naukri Re-verify: ${probe.authState}`,
      probe.message
    );
    await saveState();
    res.json({
      ok: probe.ok,
      portal: sanitizePortal(portal),
      probe,
      steps: probe.steps || [],
      message: probe.message,
      state: getSanitizedState(),
    });
    return;
  }

  const isApiPortal = portal.mode === 'api' || slug === 'direct-ats';
  if (!isApiPortal) {
    portal.connected = false;
    portal.integrationStatus = slug === 'glassdoor' ? 'Integration unavailable' : 'Authentication required';
    portal.lastVerifiedAt = new Date().toISOString();
    portal.lastSyncMessage = `${portal.name} requires an authenticated browser session (server cannot verify cookies, OTP, or CAPTCHA).`;
    await saveState();
    res.json({ ok: false, portal: sanitizePortal(portal), message: portal.lastSyncMessage, state: getSanitizedState() });
    return;
  }
  const probe = await probeLiveSource(slug, slug === 'direct-ats' ? portal.portalUrl : '');
  portal.connected = probe.ok;
  portal.integrationStatus = probe.status;
  portal.lastVerifiedAt = new Date().toISOString();
  portal.lastSyncMessage = probe.message;
  addNotification(probe.ok ? 'success' : 'error', `${portal.name} verification: ${probe.status}`, probe.message);
  await saveState();
  res.json({ ok: probe.ok, portal: sanitizePortal(portal), probe, state: getSanitizedState() });
});

app.post('/api/portals/:slug/disconnect', async (req, res) => {
  const slug = String(req.params.slug || '').toLowerCase();
  const portal = state.portals[slug];
  if (!portal) {
    res.status(404).json({ error: 'Unknown job portal.' });
    return;
  }
  const keepConfig = req.body?.keepConfig === true;
  if (slug === 'naukri') {
    await clearEncryptedNaukriSession();
    portal.sessionMeta = { hasStoredSession: false, cookieCount: 0, authCookiesFound: [], hasAuthTokenCookie: false, sessionFingerprint: '', earliestExpiry: null, latestExpiry: null };
    portal.automationBlocked = false;
    portal.blockProvider = '';
    portal.blockRef = '';
    portal.manualInterventionRequired = false;
    portal.lastVerificationSteps = [];
    if (!keepConfig) {
      portal.accountEmail = '';
      portal.authState = NAUKRI_AUTH_STATES.NOT_CONNECTED;
      portal.integrationStatus = NAUKRI_AUTH_STATES.NOT_CONNECTED;
    } else {
      portal.authState = NAUKRI_AUTH_STATES.CONFIG_SAVED;
      portal.integrationStatus = NAUKRI_AUTH_STATES.CONFIG_SAVED;
    }
  } else {
    portal.integrationStatus = 'Not connected';
  }
  portal.connected = false;
  portal.hasSessionToken = false;
  portal.sessionFingerprint = '';
  portal.lastVerifiedAt = null;
  portal.lastSyncMessage = keepConfig ? 'Encrypted session cleared; config kept.' : 'Disconnected and session cleared by user.';
  addNotification('warning', `${portal.name} disconnected`, portal.lastSyncMessage);
  await saveState();
  res.json({ ok: true, portal: sanitizePortal(portal), state: getSanitizedState() });
});

app.post('/api/ats/boards', async (req, res) => {
  const rawUrl = String(req.body?.url || '').trim();
  const parsed = parseCustomAtsBoardUrl(rawUrl);
  if (!parsed.ok) {
    res.status(400).json({ error: parsed.error });
    return;
  }
  const probe = await probeLiveSource('direct-ats', rawUrl);
  if (!probe.ok) {
    res.status(502).json({ error: probe.message });
    return;
  }
  if (!Array.isArray(state.customAtsBoards)) state.customAtsBoards = [];
  if (!state.customAtsBoards.includes(rawUrl)) state.customAtsBoards.push(rawUrl);
  const resDisc = await discoverJobsForPortals(['direct-ats'], 0);
  addNotification('success', `Added ${parsed.provider} board: ${parsed.slug}`, `${probe.count} live postings verified; ${resDisc.newlyAdded.length} new job(s) saved.`);
  await saveState();
  res.json({ ok: true, board: parsed, probe, newlyAddedCount: resDisc.newlyAdded.length, state: getSanitizedState() });
});

app.post('/api/scheduler', async (req, res) => {
  const body = req.body || {};
  const maxDailyTarget = Math.max(1, Math.min(200, Number(body.maxDailyTarget) || 50));
  const activeDays = Array.isArray(body.activeDays)
    ? body.activeDays.map((d) => String(d)).filter((d) => ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'].includes(d))
    : state.scheduler.activeDays;

  state.scheduler = {
    enabled: Boolean(body.enabled),
    startTime: typeof body.startTime === 'string' && /^\d{2}:\d{2}$/.test(body.startTime) ? body.startTime : state.scheduler.startTime,
    frequency: ['daily', 'twice', 'every6h'].includes(body.frequency) ? body.frequency : 'daily',
    maxDailyTarget,
    window: typeof body.window === 'string' && body.window.trim() ? body.window.trim().slice(0, 40) : '09:00 – 18:00',
    activeDays: activeDays.length ? activeDays : ['Mon', 'Tue', 'Wed', 'Thu', 'Fri'],
    nextRunLabel: '',
  };
  state.scheduler.nextRunLabel = computeNextRunLabel(state.scheduler);
  addNotification(
    'info',
    state.scheduler.enabled ? 'Daily scheduler enabled' : 'Daily scheduler paused',
    `${state.scheduler.nextRunLabel} · Target ${state.scheduler.maxDailyTarget}/day (Apply Now remains available anytime for extra jobs).`
  );
  await saveState();
  res.json({ ok: true, scheduler: state.scheduler, state: getSanitizedState() });
});

function recomputeAllJobScores() {
  if (!Array.isArray(state.discoveredJobs)) return 0;
  let updated = 0;
  for (const job of state.discoveredJobs) {
    if (job.isLive) {
      const rel = computeRealRelevanceScore(job, {
        preferences: state.preferences,
        profile: state.candidateProfile,
      });
      job.score = rel.score;
      job.matchReasons = rel.reasons;
      updated++;
    }
  }
  state.discoveredJobs.sort((a, b) => (Number(b.isLive) - Number(a.isLive)) || ((Number(b.score) || 0) - (Number(a.score) || 0)));
  return updated;
}

app.post('/api/preferences', async (req, res) => {
  const body = req.body || {};
  const allowedModes = ['Remote', 'Hybrid', 'On-site'];
  const allowedTypes = ['Full-time', 'Part-time', 'Internship', 'Apprenticeship', 'Contract', 'Freelance'];
  const allowedExp = ['Fresher', 'Entry-level', '0-1 years', '1-2 years', '2-3 years', '3-5 years', '5+ years'];

  const cleanStr = (v, fallback = '', max = 300) => (typeof v === 'string' ? v.trim().slice(0, max) : fallback);
  const cleanArr = (v, allow = null, fallback = []) => {
    if (!Array.isArray(v)) return fallback;
    const mapped = v.map((item) => String(item).trim()).filter(Boolean);
    return allow ? mapped.filter((item) => allow.includes(item)) : Array.from(new Set(mapped)).slice(0, 40);
  };

  const selectedRoles = cleanArr(body.selectedRoles, null, Array.isArray(state.preferences?.selectedRoles) ? state.preferences.selectedRoles : []);
  const customRoles = cleanStr(body.customRoles, state.preferences?.customRoles || '', 400);
  const legacyRoles = cleanStr(body.roles, [selectedRoles.join(', '), customRoles].filter(Boolean).join(', '), 500);
  const skills = cleanStr(body.skills, state.preferences?.skills || '', 600);
  const keywords = cleanStr(body.keywords, state.preferences?.keywords || '', 500);

  const country = cleanStr(body.country, state.preferences?.country || '', 120);
  const stateRegion = cleanStr(body.state, state.preferences?.state || '', 120);
  const cities = cleanStr(body.cities, state.preferences?.cities || '', 240);
  const legacyLocations = cleanStr(body.locations, [cities, stateRegion, country].filter(Boolean).join(', '), 400);

  const workModes = cleanArr(body.workModes, allowedModes, Array.isArray(state.preferences?.workModes) ? state.preferences.workModes : allowedModes);
  const jobTypes = cleanArr(body.jobTypes, allowedTypes, Array.isArray(state.preferences?.jobTypes) ? state.preferences.jobTypes : ['Full-time', 'Internship']);
  const experienceLevels = cleanArr(body.experienceLevels, allowedExp, Array.isArray(state.preferences?.experienceLevels) ? state.preferences.experienceLevels : []);
  const experienceLevel = cleanStr(body.experienceLevel, experienceLevels.join(', ') || state.preferences?.experienceLevel || '', 160);

  const salaryCurrency = ['INR', 'USD', 'EUR', 'GBP'].includes(body.salaryCurrency) ? body.salaryCurrency : (state.preferences?.salaryCurrency || 'INR');
  const salaryPeriod = ['annual', 'monthly'].includes(body.salaryPeriod) ? body.salaryPeriod : (state.preferences?.salaryPeriod || 'annual');
  const salaryMin = body.salaryMin !== undefined && body.salaryMin !== null ? String(body.salaryMin).trim().slice(0, 20) : (state.preferences?.salaryMin || '');
  const salaryMax = body.salaryMax !== undefined && body.salaryMax !== null ? String(body.salaryMax).trim().slice(0, 20) : (state.preferences?.salaryMax || '');
  const expectedSalary = cleanStr(
    body.expectedSalary,
    salaryMin || salaryMax ? `${salaryCurrency} ${salaryMin || '0'}${salaryMax ? ` - ${salaryMax}` : '+'} (${salaryPeriod})` : (state.preferences?.expectedSalary || ''),
    100
  );

  const remoteOnly = body.remoteOnly !== undefined ? Boolean(body.remoteOnly) : Boolean(state.preferences?.remoteOnly);
  const remoteWorldwide = body.remoteWorldwide !== undefined ? Boolean(body.remoteWorldwide) : Boolean(state.preferences?.remoteWorldwide);
  const includeInternships = body.includeInternships !== undefined ? Boolean(body.includeInternships) : Boolean(state.preferences?.includeInternships);
  const includeFresher = body.includeFresher !== undefined ? Boolean(body.includeFresher) : Boolean(state.preferences?.includeFresher);
  const allowUndisclosedSalary = body.allowUndisclosedSalary !== undefined ? Boolean(body.allowUndisclosedSalary) : (state.preferences?.allowUndisclosedSalary !== false);
  const excludePreviouslyApplied = body.excludePreviouslyApplied !== undefined ? Boolean(body.excludePreviouslyApplied) : (state.preferences?.excludePreviouslyApplied !== false);

  state.preferences = {
    saved: true,
    roles: legacyRoles,
    selectedRoles,
    customRoles,
    skills,
    keywords,
    locations: legacyLocations,
    country,
    state: stateRegion,
    cities,
    workModes,
    remoteOnly,
    remoteWorldwide,
    jobTypes,
    includeInternships,
    includeFresher,
    experienceLevel,
    experienceLevels,
    duration: cleanStr(body.duration, state.preferences?.duration || 'any', 60),
    customDuration: cleanStr(body.customDuration, state.preferences?.customDuration || '', 120),
    salaryCurrency,
    salaryPeriod,
    salaryMin,
    salaryMax,
    expectedSalary,
    allowUndisclosedSalary,
    excludeCompanies: cleanStr(body.excludeCompanies, state.preferences?.excludeCompanies || '', 400),
    excludeIndustries: cleanStr(body.excludeIndustries, state.preferences?.excludeIndustries || '', 300),
    excludeKeywords: cleanStr(body.excludeKeywords, state.preferences?.excludeKeywords || '', 400),
    excludePreviouslyApplied,
    minScore: Math.max(0, Math.min(100, Number(body.minScore ?? state.preferences?.minScore ?? 0))),
    updatedAt: new Date().toISOString(),
  };

  const rescored = recomputeAllJobScores();
  addNotification('success', 'Job preferences saved', `Preferences saved and ${rescored} live jobs re-scored.`);
  await saveState();
  res.json({ ok: true, preferences: state.preferences, rescoredJobs: rescored, state: getSanitizedState() });
});

app.post('/api/resumes', async (req, res) => {
  const name = typeof req.body?.name === 'string' ? req.body.name.trim().slice(0, 140) : '';
  const size = Math.max(0, Number(req.body?.size) || 0);
  const contentBase64 = typeof req.body?.contentBase64 === 'string' ? req.body.contentBase64 : '';
  const manualRawText = typeof req.body?.rawText === 'string' ? req.body.rawText.trim().slice(0, 80000) : '';
  if (!name && !manualRawText) {
    res.status(400).json({ error: 'Upload a resume file (PDF, DOCX, TXT) or paste your resume text.' });
    return;
  }

  let extractedText = manualRawText;
  let parser = manualRawText ? 'manual-text' : 'metadata-only';
  let warnings = [];

  if (contentBase64) {
    try {
      const cleanBase64 = contentBase64.includes(',') ? contentBase64.split(',')[1] : contentBase64;
      const buf = Buffer.from(cleanBase64, 'base64');
      if (buf.length > 10 * 1024 * 1024) {
        res.status(400).json({ error: 'Resume file exceeds 10 MB limit.' });
        return;
      }
      const parsedFile = await extractTextFromBuffer(buf, name);
      if (parsedFile.text) extractedText = parsedFile.text.slice(0, 80000);
      parser = parsedFile.parser;
      warnings = parsedFile.warnings || [];
    } catch (err) {
      warnings.push(`File decode warning: ${err?.message || 'unable to read binary'}`);
    }
  }

  const fallbackEmail = state.portals?.naukri?.accountEmail || '';
  const parsedProfile = parseCandidateProfile(extractedText, state.candidateProfile?.email || fallbackEmail);

  // Merge truthfully into verified candidate profile.
  const mergedSkills = Array.from(new Set([
    ...(parsedProfile.skills || []),
    ...(Array.isArray(state.candidateProfile?.skills) ? state.candidateProfile.skills : []),
  ]));

  state.candidateProfile = {
    fullName: parsedProfile.fullName || state.candidateProfile?.fullName || '',
    email: parsedProfile.email || state.candidateProfile?.email || '',
    phone: parsedProfile.phone || state.candidateProfile?.phone || '',
    totalExperience: parsedProfile.totalExperience || state.candidateProfile?.totalExperience || '',
    skills: mergedSkills,
    rawText: extractedText || state.candidateProfile?.rawText || '',
    sourceFile: name || state.candidateProfile?.sourceFile || 'Pasted_Resume.txt',
    updatedAt: new Date().toISOString(),
  };

  const baseName = name || 'Pasted_Resume.txt';
  const domain = getDomainBySlug(state.selectedDomain || 'full-stack');
  const atsBaseline = buildAtsTailoredResume({
    rawText: state.candidateProfile.rawText,
    profile: state.candidateProfile,
    domainSlug: domain.slug,
    customJd: state.customJd || '',
    existingResumeName: baseName,
    versionNumber: 1,
  });

  const entry = {
    id: `res_${crypto.randomUUID().slice(0, 8)}`,
    name: baseName,
    format: baseName.split('.').pop()?.toUpperCase() || 'TXT',
    kind: 'base',
    size,
    parser,
    warnings,
    domainSlug: domain.slug,
    domainName: domain.name,
    targetRole: 'Base Profile Resume',
    approvalStatus: 'Approved',
    atsScore: atsBaseline.atsScore,
    jdMatchScore: atsBaseline.jdMatchScore,
    matchedKeywords: atsBaseline.matchedKeywords,
    missingKeywords: atsBaseline.missingKeywords,
    suggestions: atsBaseline.suggestions,
    atsChecks: atsBaseline.atsChecks,
    skills: parsedProfile.skills,
    rawText: extractedText,
    sections: atsBaseline.sections,
    atsText: atsBaseline.atsText,
    uploadedAt: new Date().toISOString(),
    label: formatDateLabel(),
    primary: state.resumes.length === 0,
    appsUsed: 0,
  };
  state.resumes.unshift(entry);
  const rescored = recomputeAllJobScores();

  addNotification(
    'success',
    'Resume parsed & profile extracted',
    `"${baseName}" parsed (${parsedProfile.skills.length} skills found, ATS score ${atsBaseline.atsScore}/100, ${rescored} jobs re-scored).`
  );
  await saveState();
  res.json({
    ok: true,
    resume: entry,
    rescoredJobs: rescored,
    warnings,
    state: getSanitizedState(),
  });
});

app.post('/api/resumes/profile', async (req, res) => {
  const body = req.body || {};
  const skills = Array.isArray(body.skills)
    ? body.skills.map((s) => String(s).trim()).filter(Boolean)
    : String(body.skills ?? '')
        .split(/[,;|]+/)
        .map((s) => s.trim())
        .filter(Boolean);

  state.candidateProfile = {
    fullName: typeof body.fullName === 'string' ? body.fullName.trim().slice(0, 120) : (state.candidateProfile?.fullName || ''),
    email: typeof body.email === 'string' ? body.email.trim().slice(0, 140) : (state.candidateProfile?.email || ''),
    phone: typeof body.phone === 'string' ? body.phone.trim().slice(0, 40) : (state.candidateProfile?.phone || ''),
    totalExperience: typeof body.totalExperience === 'string' ? body.totalExperience.trim().slice(0, 60) : (state.candidateProfile?.totalExperience || ''),
    skills: Array.from(new Set(skills)).slice(0, 60),
    rawText: typeof body.rawText === 'string' ? body.rawText.trim().slice(0, 80000) : (state.candidateProfile?.rawText || ''),
    sourceFile: state.candidateProfile?.sourceFile || '',
    updatedAt: new Date().toISOString(),
  };

  if (typeof body.selectedDomain === 'string' && DOMAIN_CATALOG.some((d) => d.slug === body.selectedDomain)) {
    state.selectedDomain = body.selectedDomain;
  }
  if (typeof body.requireResumeReview === 'boolean') {
    state.requireResumeReview = body.requireResumeReview;
  }

  const rescored = recomputeAllJobScores();
  addNotification('info', 'Candidate profile updated', `Saved ${state.candidateProfile.skills.length} verified skill(s); re-scored ${rescored} live jobs.`);
  await saveState();
  res.json({ ok: true, candidateProfile: state.candidateProfile, rescoredJobs: rescored, state: getSanitizedState() });
});

app.post('/api/resumes/tailor', async (req, res) => {
  const body = req.body || {};
  const domain = getDomainBySlug(body.domainSlug || state.selectedDomain || 'full-stack');
  const customJd = typeof body.customJd === 'string' ? body.customJd.trim().slice(0, 12000) : (state.customJd || '');
  const requireReview = typeof body.requireReview === 'boolean' ? body.requireReview : (state.requireResumeReview !== false);
  const sourceResumeId = typeof body.resumeId === 'string' ? body.resumeId.trim() : '';

  const sourceResume = sourceResumeId
    ? state.resumes.find((r) => r.id === sourceResumeId)
    : (state.resumes.find((r) => r.kind === 'base') || state.resumes[0]);

  const rawText = typeof body.rawText === 'string' && body.rawText.trim()
    ? body.rawText.trim().slice(0, 80000)
    : (sourceResume?.rawText || state.candidateProfile?.rawText || '');

  // Ensure profile updates passed along with tailor request are preserved truthfully.
  if (body.profile && typeof body.profile === 'object') {
    const manualSkills = Array.isArray(body.profile.skills)
      ? body.profile.skills
      : String(body.profile.skills || '').split(/[,;|]+/).map((s) => s.trim()).filter(Boolean);
    state.candidateProfile = {
      ...state.candidateProfile,
      fullName: typeof body.profile.fullName === 'string' ? body.profile.fullName.trim().slice(0, 120) : (state.candidateProfile?.fullName || ''),
      email: typeof body.profile.email === 'string' ? body.profile.email.trim().slice(0, 140) : (state.candidateProfile?.email || ''),
      phone: typeof body.profile.phone === 'string' ? body.profile.phone.trim().slice(0, 40) : (state.candidateProfile?.phone || ''),
      totalExperience: typeof body.profile.totalExperience === 'string' ? body.profile.totalExperience.trim().slice(0, 60) : (state.candidateProfile?.totalExperience || ''),
      skills: manualSkills.length ? Array.from(new Set(manualSkills)) : (state.candidateProfile?.skills || []),
      rawText: rawText || state.candidateProfile?.rawText || '',
      updatedAt: new Date().toISOString(),
    };
  }

  const sameDomainVersions = state.resumes.filter((r) => r.kind === 'tailored' && r.domainSlug === domain.slug).length;
  const tailored = buildAtsTailoredResume({
    rawText,
    profile: state.candidateProfile,
    domainSlug: domain.slug,
    customJd,
    existingResumeName: sourceResume?.name || state.candidateProfile?.sourceFile || 'Resume',
    versionNumber: sameDomainVersions + 1,
  });

  state.selectedDomain = domain.slug;
  state.customJd = customJd;
  state.requireResumeReview = requireReview;
  state.preferences.roles = domain.targetRole;
  state.preferences.saved = true;
  state.preferences.updatedAt = new Date().toISOString();

  // Promote tailored resume as primary if auto-approved; otherwise keep review gate visible.
  if (!requireReview) {
    for (const r of state.resumes) r.primary = false;
  }

  const combinedScore = computeCombinedDomainScore(tailored.atsScore, tailored.jdMatchScore);
  const isUnder80 = combinedScore < SCORE_THRESHOLD || tailored.atsScore < SCORE_THRESHOLD || tailored.jdMatchScore < SCORE_THRESHOLD;
  const reasonParts = [];
  if (combinedScore < SCORE_THRESHOLD) reasonParts.push(`Domain Score ${combinedScore}/100 < 80`);
  if (tailored.atsScore < SCORE_THRESHOLD) reasonParts.push(`ATS ${tailored.atsScore}/100 < 80`);
  if (tailored.jdMatchScore < SCORE_THRESHOLD) reasonParts.push(`JD Match ${tailored.jdMatchScore}% < 80%`);

  const tailoredPdfName = isUnder80
    ? tailored.name.replace(/\.(docx|pdf|txt)$/i, '') + '_Updated.pdf'
    : tailored.name.replace(/\.(docx|pdf|txt)$/i, '') + '.pdf';

  const versionEntry = {
    id: `res_${crypto.randomUUID().slice(0, 8)}`,
    name: tailoredPdfName,
    format: 'PDF',
    kind: isUnder80 ? 'updated' : 'tailored',
    autoUpgraded: isUnder80,
    upgradeReason: isUnder80 ? `Auto-saved PDF to Updated Resumes: ${reasonParts.join(' · ')}` : `Tailored PDF for ${domain.name} (≥ 80)`,
    previousScore: sourceResume?.domainScore ?? Math.max(0, combinedScore - 8),
    domainScore: combinedScore,
    targetThreshold: SCORE_THRESHOLD,
    sourceResumeId: sourceResume?.id || null,
    size: Buffer.byteLength(tailored.atsText, 'utf-8'),
    domainSlug: domain.slug,
    domainName: domain.name,
    targetRole: domain.targetRole,
    approvalStatus: requireReview ? 'Pending Review' : 'Approved',
    atsScore: tailored.atsScore,
    jdMatchScore: tailored.jdMatchScore,
    matchedKeywords: tailored.matchedKeywords,
    missingKeywords: tailored.missingKeywords,
    suggestions: tailored.suggestions,
    atsChecks: tailored.atsChecks,
    summaryText: tailored.summaryText,
    sections: tailored.sections,
    atsText: tailored.atsText,
    customJdSnippet: customJd.slice(0, 300),
    uploadedAt: new Date().toISOString(),
    label: formatDateLabel(),
    primary: !requireReview,
    appsUsed: 0,
  };
  await saveResumePdfToDisk(versionEntry);
  state.resumes.unshift(versionEntry);

  const rescoredJobs = recomputeAllJobScores();

  addNotification(
    isUnder80 ? 'warning' : 'success',
    isUnder80 ? `Updated resume saved for ${domain.name} (< 80)` : `ATS resume tailored for ${domain.name}`,
    `"${versionEntry.name}" saved (Score ${combinedScore}/100 · ATS ${tailored.atsScore}/100 · JD ${tailored.jdMatchScore}%). Re-scored ${rescoredJobs} live job(s).`
  );
  await saveState();
  res.json({
    ok: true,
    resumeVersion: versionEntry,
    resume: versionEntry,
    savedToUpdatedResumes: isUnder80,
    rescoredJobs,
    state: getSanitizedState(),
  });
});

app.delete('/api/resumes/:id', async (req, res) => {
  const id = String(req.params.id || '');
  const idx = state.resumes.findIndex((r) => r.id === id);
  if (idx === -1) {
    res.status(404).json({ error: 'Resume version not found.' });
    return;
  }
  const [removed] = state.resumes.splice(idx, 1);
  await removeResumePdfFromDisk(removed);
  addNotification('info', 'Removed resume version', `Deleted "${removed.name}" and its stored PDF.`);
  await saveState();
  res.json({ ok: true, removedId: id, state: getSanitizedState() });
});

app.post('/api/resumes/:id/approve', async (req, res) => {
  const id = String(req.params.id || '');
  const target = state.resumes.find((r) => r.id === id);
  if (!target) {
    res.status(404).json({ error: 'Resume version not found.' });
    return;
  }
  for (const r of state.resumes) r.primary = false;
  target.approvalStatus = 'Approved';
  target.primary = true;
  if (target.domainSlug) state.selectedDomain = target.domainSlug;
  addNotification('success', 'Resume approved for Auto-Apply', `"${target.name}" is now active for ${target.domainName || 'matching'} applications.`);
  await saveState();
  res.json({ ok: true, resume: target, state: getSanitizedState() });
});

app.get('/api/resumes/:id/pdf', async (req, res) => {
  const id = String(req.params.id || '');
  const target = state.resumes.find((r) => r.id === id);
  if (!target) {
    res.status(404).json({ error: 'Resume version not found.' });
    return;
  }
  try {
    const existed = Boolean(target.pdfReady && target.pdfStorageKey);
    const pdfBuffer = await ensureResumePdfBuffer(target);
    if (!existed) await saveState();
    const safeName = String(target.pdfFileName || target.name || 'ATS_Resume.pdf')
      .replace(/\.[^.]+$/, '')
      .replace(/[^a-zA-Z0-9._-]/g, '_') + '.pdf';
    res.setHeader('Content-Type', 'application/pdf');
    res.setHeader('Content-Disposition', `inline; filename="${safeName}"`);
    res.setHeader('X-Content-Type-Options', 'nosniff');
    res.send(pdfBuffer);
  } catch (err) {
    console.error('Failed to stream ATS PDF:', err);
    res.status(500).json({ error: 'Failed to generate PDF preview.' });
  }
});

app.get('/api/resumes/:id/download', async (req, res) => {
  const id = String(req.params.id || '');
  const target = state.resumes.find((r) => r.id === id);
  if (!target) {
    res.status(404).json({ error: 'Resume version not found.' });
    return;
  }

  const defaultFormat = String(target.format || '').toUpperCase() === 'PDF' ? 'pdf' : 'docx';
  const format = String(req.query?.format || defaultFormat).toLowerCase();
  const safeDownloadName = String(target.name || 'ATS_Resume.pdf').replace(/[^a-zA-Z0-9._-]/g, '_');

  if (format === 'pdf') {
    try {
      const existed = Boolean(target.pdfReady && target.pdfStorageKey);
      const pdfBuffer = await ensureResumePdfBuffer(target);
      if (!existed) await saveState();
      const pdfName = safeDownloadName.replace(/\.[^.]+$/, '') + '.pdf';
      res.setHeader('Content-Type', 'application/pdf');
      res.setHeader('Content-Disposition', `attachment; filename="${pdfName}"`);
      res.setHeader('X-Content-Type-Options', 'nosniff');
      res.send(pdfBuffer);
      return;
    } catch (err) {
      console.error('Failed to generate ATS PDF:', err);
      res.status(500).json({ error: 'Failed to generate ATS-friendly PDF resume.' });
      return;
    }
  }

  if (format === 'txt') {
    const txtName = safeDownloadName.replace(/\.[^.]+$/, '') + '.txt';
    res.setHeader('Content-Type', 'text/plain; charset=utf-8');
    res.setHeader('Content-Disposition', `attachment; filename="${txtName}"`);
    res.send(target.atsText || 'No parsed text available for this resume.');
    return;
  }

  try {
    const buffer = await generateAtsDocxBuffer(target);
    const docxName = safeDownloadName.replace(/\.[^.]+$/, '') + '.docx';
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
    res.setHeader('Content-Disposition', `attachment; filename="${docxName}"`);
    res.send(Buffer.from(buffer));
  } catch (err) {
    console.error('Failed to generate ATS DOCX:', err);
    res.status(500).json({ error: 'Failed to generate ATS-friendly DOCX resume.' });
  }
});

app.post('/api/jobs/discover', async (req, res) => {
  try {
    const requestedPortals = Array.isArray(req.body?.portals) ? req.body.portals.map(String) : [];
    const minScore = Math.max(0, Math.min(100, Number(req.body?.minScore ?? 0)));

    let portalNames = requestedPortals.filter((n) => PORTAL_CATALOG.some((c) => c.name === n));
    if (portalNames.length === 0) {
      portalNames = PORTAL_CATALOG.map((c) => c.name);
    }

    const result = await discoverJobsForPortals(portalNames, minScore);
    const liveSourcesHit = Object.entries(result.sourceHealth || {})
      .filter(([, h]) => h && h.status === 'Connected' && h.count > 0)
      .map(([k]) => k);
    addNotification(
      result.newlyAdded.length > 0 ? 'success' : 'info',
      'Live job discovery completed',
      `Fetched ${result.totalLiveFetched || 0} live listings; added ${result.newlyAdded.length} new job${result.newlyAdded.length === 1 ? '' : 's'} (${result.duplicatesRemoved} duplicates skipped) across ${liveSourcesHit.length} live source${liveSourcesHit.length === 1 ? '' : 's'}.`
    );
    await saveState();
    res.json({
      ok: true,
      newlyAddedCount: result.newlyAdded.length,
      matchedCount: result.matchedCount ?? result.newlyAdded.length,
      totalLiveFetched: result.totalLiveFetched || 0,
      duplicatesRemoved: result.duplicatesRemoved,
      sourceStats: result.sourceStats,
      failedSources: result.failedSources || [],
      sourceHealth: result.sourceHealth,
      portalNotes: result.portalNotes || [],
      state: getSanitizedState(),
    });
  } catch (err) {
    console.error('Job discovery error:', err);
    res.status(500).json({ error: err.message || 'Live job discovery failed.' });
  }
});

function selectBestResume(activeDomainSlug = '', requestedResumeId = '') {
  if (requestedResumeId) {
    const exact = state.resumes.find((r) => r.id === requestedResumeId);
    if (exact) return exact;
  }
  if (activeDomainSlug) {
    const approvedDomain = state.resumes.find((r) => r.domainSlug === activeDomainSlug && r.approvalStatus === 'Approved');
    if (approvedDomain) return approvedDomain;
    const anyDomain = state.resumes.find((r) => r.domainSlug === activeDomainSlug);
    if (anyDomain) return anyDomain;
  }
  return state.resumes.find((r) => r.primary) || state.resumes[0] || null;
}

async function prepareApplicationRecord(job, { trigger = 'guided_prepare', resumeUsed = '', activeDomain = null, customJd = '', authorized = false } = {}) {
  const rel = job.isLive
    ? computeRealRelevanceScore(job, { preferences: state.preferences, profile: state.candidateProfile })
    : { score: Number(job.score) || 0, reasons: [] };
  const eligibility = evaluateJobEligibility(job, {
    profile: state.candidateProfile,
    preferences: state.preferences,
  });
  const sim = computeJdSimilarity(job, {
    domainSlug: activeDomain?.slug || '',
    resumeSkills: Array.isArray(state.candidateProfile?.skills) ? state.candidateProfile.skills : [],
    customJd,
  });

  const isNaukriJob = String(job.portal || '').toLowerCase() === 'naukri' || /naukri\.com/i.test(String(job.url || ''));
  const urlCheck = isNaukriJob
    ? await checkJobAcceptingApplications(job.url)
    : await checkApplicationUrlReachable(job.url);

  const acceptingApplications = isNaukriJob ? urlCheck.accepting : Boolean(urlCheck.reachable);
  const automationBlocked = Boolean(urlCheck.automationBlocked);

  const kit = buildOutreachKit({
    company: job.company,
    role: job.role,
    domainName: sim.domainName,
    portal: job.portal,
    profile: state.candidateProfile,
  });
  const autofill = buildAutofillPacket(state.candidateProfile, resumeUsed);
  const now = new Date();

  let status = 'Ready to Apply';
  let failureReason = '';
  let workflowStep = '03 Ready to Apply';
  let note = `Eligibility: ${eligibility.summary}. Review, authorize, open the employer form, submit, and verify confirmation.`;

  if (!eligibility.eligible) {
    status = 'Failed';
    failureReason = eligibility.summary;
    workflowStep = '00 Excluded by Preferences';
    note = `Skipped: ${eligibility.reasons.join(' · ')}`;
  } else if (acceptingApplications === false) {
    status = 'Failed';
    failureReason = urlCheck.error || `Application URL closed or unreachable (HTTP ${urlCheck.status || 0}).`;
    workflowStep = '00 Closed / Unreachable';
    note = `Cannot apply: ${failureReason}`;
  } else if (automationBlocked) {
    status = 'Awaiting Manual Action';
    failureReason = urlCheck.error || 'Naukri blocked automated server check.';
    workflowStep = '04 Manual Browser Submit Required';
    note = `${failureReason} Open the listing in your logged-in browser, submit manually, and record confirmation.`;
  } else if (isNaukriJob) {
    const naukriAuth = state.portals?.naukri?.authState;
    if (naukriAuth !== NAUKRI_AUTH_STATES.AUTHENTICATED) {
      status = 'Awaiting Manual Action';
      failureReason = `Naukri auth state is "${naukriAuth || NAUKRI_AUTH_STATES.NOT_CONNECTED}".`;
      workflowStep = '04 Re-authenticate Naukri or Submit Manually';
      note = `Naukri is not Authenticated (${naukriAuth || NAUKRI_AUTH_STATES.NOT_CONNECTED}). Re-authenticate first or apply manually in your browser.`;
    } else if (authorized) {
      status = 'Awaiting Manual Action';
      workflowStep = '04 Submit & Verify Confirmation';
      note = 'Authorized check completed. Submit inside your Naukri browser session and record the confirmation reference.';
    }
  } else if (authorized) {
    status = 'Awaiting Manual Action';
    workflowStep = '04 Open Employer Form & Submit';
    note = `Employer form verified live (HTTP ${urlCheck.status || 200}). Open the application page, complete & submit, then record confirmation.`;
  }

  return {
    id: `app_${crypto.randomUUID().slice(0, 8)}`,
    jobId: job.id,
    company: job.company,
    role: job.role,
    platform: job.portal,
    source: job.source || job.portal,
    isLive: Boolean(job.isLive),
    location: job.location || 'Not specified',
    workMode: job.workMode || deriveWorkMode(job.location),
    salary: job.salary || 'Not disclosed',
    employmentType: job.employmentType || 'Full-time',
    experience: job.experience || 'Not specified',
    postedAt: job.postedAt || '',
    domainSlug: sim.domainSlug,
    domainName: sim.domainName,
    jdMatchScore: sim.jdMatchScore,
    score: rel.score,
    matchReasons: rel.reasons,
    eligibility,
    acceptingApplications,
    automationBlocked,
    resumeUsed: resumeUsed || 'No_Resume_Uploaded_Yet.pdf',
    date: formatDateLabel(now),
    appDate: formatDateLabel(now),
    appTime: formatTimeLabel(now),
    dateTime: formatDateTimeLabel(now),
    sortDate: Date.now(),
    status,
    trigger,
    url: job.url,
    companyUrl: job.companyUrl || job.url,
    urlCheck,
    coverLetter: kit.coverLetter,
    autofillPacket: autofill,
    confirmationRef: '',
    confirmationUrl: '',
    failureReason,
    approvedAt: authorized ? now.toISOString() : null,
    submittedAt: null,
    verifiedAt: null,
    workflowStep,
    note,
  };
}

// Honest Apply Now: NEVER invents fake companies or marks an application Submitted without real user verification.
app.post('/api/applications/apply-now', async (req, res) => {
  ensureDailyCountersFresh();
  const body = req.body || {};
  const requestedCount = Math.max(1, Math.min(20, Number(body.count) || 5));
  const minScore = Math.max(0, Math.min(100, Number(body.minScore ?? 50)));
  const specificJobId = typeof body.jobId === 'string' ? body.jobId.trim() : '';
  const activeDomainSlug = typeof body.domainSlug === 'string' ? body.domainSlug.trim() : '';
  const activeDomain = activeDomainSlug ? getDomainBySlug(activeDomainSlug) : null;
  const customJd = typeof body.customJd === 'string' ? body.customJd.trim() : (state.customJd || '');
  const matchedResume = selectBestResume(activeDomain?.slug || '', typeof body.resumeId === 'string' ? body.resumeId.trim() : '');
  const resumeUsedName = matchedResume?.name || 'No_Resume_Uploaded_Yet.pdf';

  const appliedJobKeys = new Set(
    state.applications.map((a) => `${a.company.toLowerCase()}::${a.role.toLowerCase()}`)
  );

  let candidates = [];
  if (specificJobId) {
    const exact = state.discoveredJobs.find((j) => j.id === specificJobId);
    if (!exact) {
      res.status(404).json({ error: 'Selected job was not found.' });
      return;
    }
    const exactKey = `${exact.company.toLowerCase()}::${exact.role.toLowerCase()}`;
    if (appliedJobKeys.has(exactKey)) {
      res.status(409).json({ error: `Application already prepared/tracked for ${exact.role} at ${exact.company}.` });
      return;
    }
    candidates = [exact];
  } else {
    // Only use REAL live discovered jobs (never invent EXTRA_COMPANIES!).
    const targetPortals = Array.isArray(body.portals) && body.portals.length > 0
      ? body.portals.map((p) => String(p).toLowerCase())
      : null;
    candidates = state.discoveredJobs
      .filter((j) => {
        if (!j.isLive) return false;
        const key = `${j.company.toLowerCase()}::${j.role.toLowerCase()}`;
        if (appliedJobKeys.has(key)) return false;
        if (targetPortals && !targetPortals.includes(String(j.portal || '').toLowerCase())) return false;
        if (activeDomain && (j.domainSlug || classifyJobDomain(j)) !== activeDomain.slug) return false;
        const rel = computeRealRelevanceScore(j, { preferences: state.preferences, profile: state.candidateProfile });
        return rel.score >= minScore;
      })
      .slice(0, requestedCount);

    if (candidates.length === 0) {
      res.status(400).json({
        error: 'No matching live jobs found yet. Run a Live Job Discovery scan first or lower the minimum relevance score.',
        code: 'NO_LIVE_JOBS',
      });
      return;
    }
  }

  const results = [];
  let awaitingApprovalCount = 0;
  let failedCount = 0;
  for (const job of candidates) {
    const rec = await prepareApplicationRecord(job, {
      trigger: 'apply_now',
      resumeUsed: resumeUsedName,
      activeDomain,
      customJd,
    });
    state.applications.unshift(rec);
    results.push(rec);
    if (rec.status === 'Failed') failedCount++;
    else awaitingApprovalCount++;
  }

  addNotification(
    awaitingApprovalCount > 0 ? 'info' : 'error',
    `Prepared ${awaitingApprovalCount} real application${awaitingApprovalCount === 1 ? '' : 's'}`,
    `${awaitingApprovalCount} awaiting your approval & guided submit · ${failedCount} failed URL check. Nothing is marked Submitted until you verify confirmation.`
  );

  await saveState();
  res.json({
    ok: true,
    appliedCount: 0,
    submittedCount: 0,
    verifiedCount: 0,
    pendingCount: awaitingApprovalCount,
    awaitingApprovalCount,
    failedCount,
    totalProcessed: results.length,
    resumeUsed: resumeUsedName,
    domainName: activeDomain?.name || '',
    results,
    state: getSanitizedState(),
  });
});

app.post('/api/applications/prepare', async (req, res) => {
  const jobId = String(req.body?.jobId || '').trim();
  const job = state.discoveredJobs.find((j) => j.id === jobId);
  if (!job) {
    res.status(404).json({ error: 'Job not found.' });
    return;
  }
  const existing = state.applications.find((a) => a.jobId === jobId || (`${a.company.toLowerCase()}::${a.role.toLowerCase()}` === `${job.company.toLowerCase()}::${job.role.toLowerCase()}`));
  if (existing) {
    res.json({ ok: true, alreadyExists: true, application: existing, state: getSanitizedState() });
    return;
  }
  const resume = selectBestResume(job.domainSlug || '');
  const rec = await prepareApplicationRecord(job, {
    trigger: 'guided_prepare',
    resumeUsed: resume?.name || 'No_Resume_Uploaded_Yet.pdf',
  });
  state.applications.unshift(rec);
  addNotification('info', `Prepared: ${job.company}`, `${job.role} is ready for review & guided submission (${rec.status}).`);
  await saveState();
  res.json({ ok: true, application: rec, state: getSanitizedState() });
});

// Authorized single/batch application execution endpoint:
// - Stops immediately if portal auth is expired/failed for Naukri
// - Prevents duplicates (Already Applied)
// - Checks real eligibility against resume + whether job is accepting applications
// - NEVER marks Submitted without real confirmation evidence!
app.post('/api/applications/execute', async (req, res) => {
  const jobId = String(req.body?.jobId || '').trim();
  const userAuthorized = Boolean(req.body?.userAuthorized);
  const job = state.discoveredJobs.find((j) => j.id === jobId);
  if (!job) {
    res.status(404).json({ error: 'Job not found.' });
    return;
  }

  // Duplicate check (by jobId, URL, or company+role)
  const key = `${job.company.toLowerCase()}::${job.role.toLowerCase()}`;
  const duplicate = state.applications.find((a) =>
    a.jobId === jobId
    || (job.url && a.url === job.url)
    || (`${String(a.company || '').toLowerCase()}::${String(a.role || '').toLowerCase()}` === key)
  );
  if (duplicate) {
    res.status(409).json({
      ok: false,
      status: 'Already Applied',
      error: `Duplicate blocked — "${job.role}" at ${job.company} is already tracked (${duplicate.status}).`,
      application: duplicate,
      state: getSanitizedState(),
    });
    return;
  }

  const isNaukriJob = String(job.portal || '').toLowerCase() === 'naukri' || /naukri\.com/i.test(String(job.url || ''));
  if (isNaukriJob && userAuthorized) {
    const portal = state.portals.naukri;
    // Live session expiry check before attempting Naukri execution
    if (portal && portal.authState === NAUKRI_AUTH_STATES.AUTHENTICATED) {
      const check = await verifyNaukriSession({ targetUrl: NAUKRI_URLS.HOMEPAGE, hasConfig: true });
      portal.lastVerifiedAt = check.checkedAt;
      portal.authState = check.authState;
      portal.integrationStatus = check.authState;
      portal.connected = check.ok;
      portal.automationBlocked = Boolean(check.automationBlocked);
      portal.blockRef = check.blockRef || portal.blockRef || '';
      portal.lastSyncMessage = check.message;
      if (!check.ok) {
        addNotification('warning', `Automation stopped: Naukri ${check.authState}`, check.message);
        await saveState();
        res.status(check.automationBlocked ? 403 : 401).json({
          ok: false,
          authStopped: true,
          authState: check.authState,
          automationBlocked: Boolean(check.automationBlocked),
          error: check.message,
          manualUrl: job.url,
          state: getSanitizedState(),
        });
        return;
      }
    }
  }

  const resume = selectBestResume(job.domainSlug || '');
  const rec = await prepareApplicationRecord(job, {
    trigger: userAuthorized ? 'authorized_execute' : 'eligibility_check',
    resumeUsed: resume?.name || 'No_Resume_Uploaded_Yet.pdf',
    authorized: userAuthorized,
  });
  state.applications.unshift(rec);
  addNotification(
    rec.status === 'Failed' ? 'error' : (rec.status === 'Awaiting Manual Action' ? 'warning' : 'info'),
    `${rec.status}: ${rec.company}`,
    rec.note
  );
  await saveState();
  res.json({
    ok: rec.status !== 'Failed',
    status: rec.status,
    submitted: false, // Never report Submitted without real confirmation evidence!
    application: rec,
    state: getSanitizedState(),
  });
});

app.post('/api/applications/:id/approve', async (req, res) => {
  const appId = String(req.params.id || '');
  const record = state.applications.find((a) => a.id === appId);
  if (!record) {
    res.status(404).json({ error: 'Application not found.' });
    return;
  }
  record.approvedAt = new Date().toISOString();
  record.status = 'Awaiting Manual Action';
  record.workflowStep = '04 Open Employer Form & Submit';
  record.note = `Approved by user at ${formatDateTimeLabel()}. Open the real employer page, complete fields from your packet, finish any OTP/CAPTCHA, submit, then record your confirmation reference.`;
  addNotification('warning', `Ready to submit: ${record.company}`, `Approved "${record.role}". Open the application link to complete submission and verify.`);
  await saveState();
  res.json({ ok: true, application: record, state: getSanitizedState() });
});

app.post('/api/applications/:id/verify-submission', async (req, res) => {
  const appId = String(req.params.id || '');
  const record = state.applications.find((a) => a.id === appId);
  if (!record) {
    res.status(404).json({ error: 'Application not found.' });
    return;
  }
  const confirmationRef = String(req.body?.confirmationRef || '').trim().slice(0, 140);
  const confirmationUrl = String(req.body?.confirmationUrl || '').trim().slice(0, 400);
  if (!confirmationRef && !confirmationUrl) {
    res.status(400).json({ error: 'Provide a confirmation email subject, reference ID, or receipt URL before marking Submitted.' });
    return;
  }
  if (confirmationUrl && !isValidUrl(confirmationUrl)) {
    res.status(400).json({ error: 'Confirmation URL must start with http:// or https://.' });
    return;
  }
  const nowIso = new Date().toISOString();
  record.status = 'Submitted';
  record.submittedAt = record.submittedAt || nowIso;
  record.verifiedAt = nowIso;
  record.confirmationRef = confirmationRef;
  record.confirmationUrl = confirmationUrl;
  record.failureReason = '';
  record.workflowStep = '06 Verified & Submitted';
  record.note = `Submission confirmed${confirmationRef ? ` (Ref: ${confirmationRef})` : ''}. Verified at ${formatDateTimeLabel()}.`;
  state.dailyCounters.extraApplied = (Number(state.dailyCounters.extraApplied) || 0) + 1;
  addNotification('success', `Submitted & verified: ${record.company}`, `${record.role} confirmed Submitted${confirmationRef ? ` (${confirmationRef})` : ''}.`);
  await saveState();
  res.json({ ok: true, application: record, state: getSanitizedState() });
});

app.post('/api/applications/:id/fail', async (req, res) => {
  const appId = String(req.params.id || '');
  const record = state.applications.find((a) => a.id === appId);
  if (!record) {
    res.status(404).json({ error: 'Application not found.' });
    return;
  }
  const reason = String(req.body?.reason || '').trim().slice(0, 300) || 'Submission failed on employer page.';
  record.status = 'Failed';
  record.failureReason = reason;
  record.workflowStep = '00 Failed';
  record.note = `Failed: ${reason}`;
  addNotification('error', `Application failed: ${record.company}`, reason);
  await saveState();
  res.json({ ok: true, application: record, state: getSanitizedState() });
});

const ALLOWED_APP_STATUSES = [
  'Discovered',
  'Matched',
  'Ready to Apply',
  'Awaiting Manual Action',
  'Submitted',
  'Failed',
  'Already Applied',
  // Legacy / extended lifecycle compatibility:
  'Shortlisted',
  'Prepared',
  'Awaiting Approval',
  'Manual Action Required',
  'Confirmation Verified',
  'Interview Scheduled',
  'Offer Received',
  'Rejected',
  'Withdrawn',
  'Applied',
  'Under Review',
  'Pending',
];

app.post('/api/applications/:id/status', async (req, res) => {
  const appId = String(req.params.id || '');
  const nextStatus = String(req.body?.status || '').trim();
  if (!ALLOWED_APP_STATUSES.includes(nextStatus)) {
    res.status(400).json({ error: 'Invalid application status.' });
    return;
  }
  const record = state.applications.find((a) => a.id === appId);
  if (!record) {
    res.status(404).json({ error: 'Application not found.' });
    return;
  }
  record.status = nextStatus;
  if (nextStatus === 'Confirmation Verified' && !record.verifiedAt) {
    record.verifiedAt = new Date().toISOString();
    record.workflowStep = '06 Verified & Synced';
  }
  record.note = typeof req.body?.note === 'string' && req.body.note.trim()
    ? req.body.note.trim().slice(0, 500)
    : `Status updated to ${nextStatus}.`;
  addNotification('info', `Application updated: ${record.company}`, `${record.role} marked as ${nextStatus}.`);
  await saveState();
  res.json({ ok: true, application: record, state: getSanitizedState() });
});

function buildOutreachKit({ company, role, domainName, portal, profile }) {
  const safeCompany = String(company || 'the hiring team').trim();
  const safeRole = String(role || 'Software Engineer').trim();
  const safeDomain = String(domainName || 'your engineering team').trim();
  const safePortal = String(portal || 'your careers page').trim();
  const name = String(profile?.fullName || '').trim() || '[Your Full Name]';
  const email = String(profile?.email || '').trim();
  const phone = String(profile?.phone || '').trim();
  const exp = String(profile?.totalExperience || '').trim();
  const skills = Array.isArray(profile?.skills) && profile.skills.length > 0
    ? profile.skills.slice(0, 6).join(', ')
    : '[add your verified key skills]';
  const contactLine = [email, phone].filter(Boolean).join(' · ');

  const coverLetter = [
    `Dear ${safeCompany} Hiring Team,`,
    '',
    `I am writing to express my strong interest in the ${safeRole} position at ${safeCompany}, found via ${safePortal}.`,
    '',
    `${exp ? `With ${exp} of hands-on experience` : 'With my hands-on background'} focused on ${safeDomain}, I have worked with ${skills}. I am excited to bring this practical foundation to ${safeCompany} and contribute to reliable, high-impact delivery from day one.`,
    '',
    'Please find my ATS-friendly resume attached for review. I would welcome the opportunity to discuss how my skills align with your team’s goals.',
    '',
    'Thank you for your time and consideration.',
    '',
    'Best regards,',
    name,
    contactLine,
  ].filter((line, idx, arr) => !(line === '' && arr[idx - 1] === '')).join('\n').trim();

  const coldDm = [
    `Hi [Recruiter / Hiring Manager Name],`,
    '',
    `I just applied for the ${safeRole} role at ${safeCompany} (${safePortal}). My background includes ${skills}${exp ? ` (${exp} experience)` : ''}, and I’d love to connect in case my profile matches what your team is looking for.`,
    '',
    `Thanks so much!`,
    `${name}`,
  ].join('\n');

  const followUpEmail = [
    `Subject: Follow-up on ${safeRole} application — ${name}`,
    '',
    `Hi ${safeCompany} Talent Team,`,
    '',
    `I hope you’re doing well. I recently submitted my application for the ${safeRole} opening at ${safeCompany} and wanted to briefly reiterate my enthusiasm for the role.`,
    '',
    `My core toolkit includes ${skills}. Please let me know if there is any additional information I can share to support your review.`,
    '',
    `Best regards,`,
    name,
    contactLine,
  ].join('\n').trim();

  return { coverLetter, coldDm, followUpEmail };
}

app.patch('/api/applications/:id', async (req, res) => {
  const appId = String(req.params.id || '');
  const record = state.applications.find((a) => a.id === appId);
  if (!record) {
    res.status(404).json({ error: 'Application not found.' });
    return;
  }
  const body = req.body || {};
  if (typeof body.status === 'string' && body.status.trim()) {
    const nextStatus = body.status.trim();
    if (!ALLOWED_APP_STATUSES.includes(nextStatus)) {
      res.status(400).json({ error: 'Invalid application status.' });
      return;
    }
    record.status = nextStatus;
    if (nextStatus === 'Applied') record.workflowStep = '07 Sync DB & Excel';
  }
  if (typeof body.note === 'string') record.note = body.note.trim().slice(0, 500);
  if (typeof body.followUpDate === 'string') record.followUpDate = body.followUpDate.trim().slice(0, 20);
  if (typeof body.interviewDate === 'string') record.interviewDate = body.interviewDate.trim().slice(0, 20);
  if (typeof body.contactName === 'string') record.contactName = body.contactName.trim().slice(0, 120);
  if (typeof body.starred === 'boolean') record.starred = body.starred;
  if (Array.isArray(body.prepChecklist)) {
    record.prepChecklist = Array.from(new Set(body.prepChecklist.map((k) => String(k).slice(0, 60)))).slice(0, 12);
  }
  record.updatedAt = new Date().toISOString();
  addNotification('info', `Updated ${record.company}`, `${record.role} details saved (${record.status}).`);
  await saveState();
  res.json({ ok: true, application: record, state: getSanitizedState() });
});

app.delete('/api/applications/:id', async (req, res) => {
  const appId = String(req.params.id || '');
  const idx = state.applications.findIndex((a) => a.id === appId);
  if (idx === -1) {
    res.status(404).json({ error: 'Application not found.' });
    return;
  }
  const [removed] = state.applications.splice(idx, 1);
  addNotification('info', `Removed ${removed.company}`, `${removed.role} deleted from tracker.`);
  await saveState();
  res.json({ ok: true, removedId: appId, state: getSanitizedState() });
});

app.post('/api/applications/:id/kit', (req, res) => {
  const appId = String(req.params.id || '');
  const record = state.applications.find((a) => a.id === appId);
  if (!record) {
    res.status(404).json({ error: 'Application not found.' });
    return;
  }
  const kit = buildOutreachKit({
    company: record.company,
    role: record.role,
    domainName: record.domainName,
    portal: record.platform,
    profile: state.candidateProfile,
  });
  res.json({ ok: true, kit, company: record.company, role: record.role });
});

app.post('/api/outreach/kit', (req, res) => {
  const body = req.body || {};
  const domain = getDomainBySlug(body.domainSlug || state.selectedDomain || 'full-stack');
  const kit = buildOutreachKit({
    company: body.company || '[Target Company]',
    role: body.role || domain.targetRole,
    domainName: domain.name,
    portal: body.portal || 'your careers page',
    profile: state.candidateProfile,
  });
  res.json({ ok: true, kit });
});

app.post('/api/jobs/:id/bookmark', async (req, res) => {
  const jobId = String(req.params.id || '');
  const job = state.discoveredJobs.find((j) => j.id === jobId);
  if (!job) {
    res.status(404).json({ error: 'Job not found.' });
    return;
  }
  job.saved = !job.saved;
  await saveState();
  res.json({ ok: true, saved: job.saved, jobId, state: getSanitizedState() });
});

app.post('/api/notifications/read-all', async (_req, res) => {
  for (const n of state.notifications) n.read = true;
  await saveState();
  res.json({ ok: true, state: getSanitizedState() });
});

function sanitizeExcelText(value) {
  return String(value ?? '').replace(/[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]/g, '').trim();
}

function cleanResumeDisplayName(name) {
  let cleaned = sanitizeExcelText(name || 'Default_Profile_Resume.pdf');
  // Remove any accidental repeated/excess extensions like .pdf.pdf, .docx.docx, .xlsx.xlsx
  cleaned = cleaned.replace(/(\.(pdf|docx|doc|txt|md|xlsx|csv))(\.\2)+$/i, '$1');
  cleaned = cleaned.replace(/\.(pdf|docx|doc|txt|md)\.(pdf|docx|doc|txt|md|xlsx|csv)$/i, '.$1');
  return cleaned || 'Default_Profile_Resume.pdf';
}

function safeHyperlinkUrl(raw) {
  const s = sanitizeExcelText(raw);
  if (!/^https?:\/\//i.test(s)) return '';
  try {
    return new URL(s).toString();
  } catch {
    return '';
  }
}

function normalizeApplicationForExport(a) {
  const seed = findSeedMeta(a.platform, a.company, a.role);
  const dtParts = String(a.dateTime || '').split('·').map((s) => s.trim());
  const jobUrl = safeHyperlinkUrl(a.url || seed?.url || '');
  const companyUrl = safeHyperlinkUrl(a.companyUrl || resolveCompanyCareersUrl(a.company, a.role));
  return {
    company: sanitizeExcelText(a.company || ''),
    role: sanitizeExcelText(a.role || ''),
    portal: sanitizeExcelText(a.platform || ''),
    appDate: sanitizeExcelText(a.appDate || a.date || dtParts[0] || ''),
    appTime: sanitizeExcelText(a.appTime || dtParts[1] || ''),
    salary: sanitizeExcelText(a.salary || 'Not disclosed'),
    location: sanitizeExcelText(a.location || 'Not specified'),
    workMode: sanitizeExcelText(a.workMode || deriveWorkMode(a.location)),
    employmentType: sanitizeExcelText(a.employmentType || 'Full-time'),
    experience: sanitizeExcelText(a.experience || 'Not specified'),
    score: Number.isFinite(Number(a.score)) ? Number(a.score) : 0,
    jobUrl,
    companyUrl,
    status: sanitizeExcelText(a.status || 'Awaiting Approval'),
    confirmationRef: sanitizeExcelText(a.confirmationRef || (a.confirmationUrl ? a.confirmationUrl : '')),
    resumeUsed: cleanResumeDisplayName(a.resumeUsed || 'Default_Profile_Resume.pdf'),
    notes: sanitizeExcelText([
      a.failureReason ? `Failure: ${a.failureReason}` : '',
      a.note || '',
      a.verifiedAt ? `Verified: ${a.verifiedAt.slice(0, 10)}` : '',
      a.followUpDate ? `Follow-up: ${a.followUpDate}` : '',
      a.interviewDate ? `Interview: ${a.interviewDate}` : '',
      a.contactName ? `Contact: ${a.contactName}` : '',
      a.starred ? 'Priority ★' : '',
    ].filter(Boolean).join(' · ')),
    trigger: a.trigger || 'guided_prepare',
    domainName: sanitizeExcelText(a.domainName || ''),
  };
}

const DISCOVERED_JOB_COLUMNS = [
  { header: 'Serial No', key: 'serialNo', width: 10 },
  { header: 'Company', key: 'company', width: 24 },
  { header: 'Job Title', key: 'role', width: 34 },
  { header: 'Source Portal', key: 'portal', width: 16 },
  { header: 'Location', key: 'location', width: 22 },
  { header: 'Work Mode', key: 'workMode', width: 12 },
  { header: 'Experience', key: 'experience', width: 16 },
  { header: 'Salary', key: 'salary', width: 18 },
  { header: 'Posted Date', key: 'postedDate', width: 14 },
  { header: 'Relevance Score', key: 'score', width: 14 },
  { header: 'Live Verified', key: 'liveFlag', width: 13 },
  { header: 'Application URL', key: 'jobUrl', width: 48 },
];

function normalizeJobsForExport() {
  return state.discoveredJobs.map((j, idx) => {
    const rel = j.isLive
      ? computeRealRelevanceScore(j, { preferences: state.preferences, profile: state.candidateProfile })
      : { score: Number(j.score) || 0 };
    return {
      serialNo: idx + 1,
      company: sanitizeExcelText(j.company || ''),
      role: sanitizeExcelText(j.role || ''),
      portal: sanitizeExcelText(j.portal || ''),
      location: sanitizeExcelText(j.location || 'Not specified'),
      workMode: sanitizeExcelText(j.workMode || 'Remote'),
      experience: sanitizeExcelText(j.experience || 'Not specified'),
      salary: sanitizeExcelText(j.salary || 'Not disclosed'),
      postedDate: sanitizeExcelText(String(j.postedAt || '').slice(0, 10)),
      score: rel.score,
      liveFlag: j.isLive ? 'Yes (Live API)' : 'Legacy',
      jobUrl: safeHyperlinkUrl(j.url || ''),
    };
  });
}

function buildSummaryMetrics(ordered) {
  const m = computeDashboardMetrics(state.discoveredJobs, state.applications, state.sourceHealth, Number(state.preferences?.minScore ?? 60));
  const metrics = [
    { metric: 'Total Jobs Discovered', value: m.totalJobsDiscovered },
    { metric: 'Live API Jobs Verified', value: m.liveJobsDiscovered },
    { metric: 'Relevant Jobs (Above Min Score)', value: m.relevantJobs },
    { metric: 'Jobs Shortlisted / Saved', value: m.jobsShortlisted },
    { metric: 'Applications Prepared', value: m.applicationsPrepared },
    { metric: 'Applications Awaiting Approval', value: m.applicationsAwaitingApproval },
    { metric: 'Manual Action Required', value: m.applicationsManualAction },
    { metric: 'Submitted & Verified', value: m.applicationsVerified },
    { metric: 'Failed Applications', value: m.applicationsFailed },
    { metric: 'Interviews / Offers', value: m.interviewsReceived },
    { metric: 'Live Verified Sources', value: m.liveConnectedSources },
    { metric: 'Legacy Unverified Records', value: m.applicationsLegacyUnverified },
    { metric: 'Duplicates Blocked', value: Number(state.duplicatesBlocked) || 0 },
    { metric: 'Report Generated At', value: formatDateTimeLabel() },
  ];

  const portalCounts = {};
  const domainCounts = {};
  ordered.forEach((a) => {
    const p = a.portal || 'Unknown';
    portalCounts[p] = (portalCounts[p] || 0) + 1;
    const d = a.domainName || 'General / Full Stack';
    domainCounts[d] = (domainCounts[d] || 0) + 1;
  });

  const portalBreakdown = Object.entries(portalCounts)
    .sort((a, b) => b[1] - a[1])
    .map(([label, count]) => ({ label, count }));

  const domainBreakdown = Object.entries(domainCounts)
    .sort((a, b) => b[1] - a[1])
    .map(([label, count]) => ({ label, count }));

  return { metrics, portalBreakdown, domainBreakdown };
}

const EXCEL_COLUMNS = [
  { header: 'Serial No', key: 'serialNo', width: 11 },
  { header: 'Company Name', key: 'company', width: 24 },
  { header: 'Job Role', key: 'role', width: 32 },
  { header: 'Job Portal', key: 'portal', width: 18 },
  { header: 'App Date', key: 'appDate', width: 15 },
  { header: 'App Time', key: 'appTime', width: 12 },
  { header: 'Salary', key: 'salary', width: 18 },
  { header: 'Location', key: 'location', width: 20 },
  { header: 'Work Mode', key: 'workMode', width: 13 },
  { header: 'Employment Type', key: 'employmentType', width: 17 },
  { header: 'Experience', key: 'experience', width: 14 },
  { header: 'Relevance Score', key: 'score', width: 14 },
  { header: 'Job URL', key: 'jobUrl', width: 48 },
  { header: 'Company Careers URL', key: 'companyUrl', width: 42 },
  { header: 'Status', key: 'status', width: 22 },
  { header: 'Confirmation Evidence', key: 'confirmationRef', width: 28 },
  { header: 'Resume Used', key: 'resumeUsed', width: 30 },
  { header: 'Additional Notes', key: 'notes', width: 44 },
];

app.get('/api/reports/preview', (_req, res) => {
  const ordered = [...state.applications].reverse().map((raw, idx) => {
    const r = normalizeApplicationForExport(raw);
    return { serialNo: idx + 1, ...r };
  });
  const jobsRows = normalizeJobsForExport();
  const summary = buildSummaryMetrics(ordered);
  res.json({
    ok: true,
    fileName: 'AI_JobApply_Tracker.xlsx',
    sheets: ['Applications', 'Discovered Jobs', 'Dashboard Summary'],
    columns: EXCEL_COLUMNS.map((c) => ({ header: c.header, key: c.key })),
    rows: ordered,
    jobsColumns: DISCOVERED_JOB_COLUMNS.map((c) => ({ header: c.header, key: c.key })),
    jobsRows,
    summary,
  });
});

app.get('/api/reports/export', async (req, res) => {
  const format = String(req.query?.format || 'xlsx').toLowerCase();
  const includeSummary = req.query?.includeSummary !== '0';

  if (format === 'csv') {
    const headers = EXCEL_COLUMNS.map((c) => c.header);
    const ordered = [...state.applications].reverse();
    const rows = ordered.map((a, idx) => {
      const r = normalizeApplicationForExport(a);
      return [
        idx + 1,
        r.company,
        r.role,
        r.portal,
        r.appDate,
        r.appTime,
        r.salary,
        r.location,
        r.workMode,
        r.employmentType,
        r.experience,
        r.score,
        r.jobUrl,
        r.companyUrl,
        r.status,
        r.confirmationRef,
        r.resumeUsed,
        r.notes,
      ];
    });
    const csvBody = [headers, ...rows]
      .map((r) => r.map(escapeCsvCell).join(','))
      .join('\r\n');
    const csvBuffer = Buffer.from(`\uFEFF${csvBody}`, 'utf-8');
    res.setHeader('Content-Type', 'text/csv; charset=utf-8');
    res.setHeader('Content-Disposition', 'attachment; filename="AI_JobApply_Tracker.csv"');
    res.setHeader('Content-Length', String(csvBuffer.length));
    res.setHeader('Cache-Control', 'no-store');
    res.setHeader('X-Content-Type-Options', 'nosniff');
    res.send(csvBuffer);
    return;
  }

  try {
    const workbook = new ExcelJS.Workbook();
    workbook.creator = 'AI JobApply';
    workbook.lastModifiedBy = 'AI JobApply';
    workbook.created = new Date();
    workbook.modified = new Date();
    workbook.properties.date1904 = false;

    const sheet = workbook.addWorksheet('Applications', {
      views: [{ state: 'frozen', ySplit: 1 }],
      pageSetup: {
        orientation: 'landscape',
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 0,
        horizontalDpi: 300,
        verticalDpi: 300,
      },
    });
    sheet.columns = EXCEL_COLUMNS;

    const headerRow = sheet.getRow(1);
    headerRow.height = 24;
    headerRow.eachCell({ includeEmpty: true }, (cell) => {
      cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, name: 'Calibri', size: 11 };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF9B2F00' } };
      cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: false };
      cell.border = {
        bottom: { style: 'thin', color: { argb: 'FF7A2400' } },
      };
    });

    // Append oldest-to-newest with sequential Serial No 1..N
    const orderedNormalized = [...state.applications].reverse().map((raw) => normalizeApplicationForExport(raw));
    orderedNormalized.forEach((r, idx) => {
      const row = sheet.addRow({
        serialNo: idx + 1,
        company: r.company,
        role: r.role,
        portal: r.portal,
        appDate: r.appDate,
        appTime: r.appTime,
        salary: r.salary,
        location: r.location,
        workMode: r.workMode,
        employmentType: r.employmentType,
        experience: r.experience,
        score: r.score,
        jobUrl: r.jobUrl,
        companyUrl: r.companyUrl,
        status: r.status,
        confirmationRef: r.confirmationRef,
        resumeUsed: r.resumeUsed,
        notes: r.notes,
      });
      row.height = 20;

      row.eachCell({ includeEmpty: true }, (cell) => {
        cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF1E1B19' } };
        cell.alignment = { vertical: 'middle', horizontal: 'left', wrapText: false };
        cell.border = {
          bottom: { style: 'thin', color: { argb: 'FFE7D8D3' } },
        };
        if (idx % 2 === 1) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFAF2EE' } };
        }
      });

      if (r.jobUrl) {
        const urlCell = row.getCell('jobUrl');
        urlCell.value = { text: r.jobUrl, hyperlink: r.jobUrl };
        urlCell.font = { color: { argb: 'FF006399' }, underline: true, name: 'Calibri', size: 10 };
      }
      if (r.companyUrl) {
        const compCell = row.getCell('companyUrl');
        compCell.value = { text: r.companyUrl, hyperlink: r.companyUrl };
        compCell.font = { color: { argb: 'FF9B2F00' }, underline: true, name: 'Calibri', size: 10 };
      }
    });

    sheet.autoFilter = {
      from: { row: 1, column: 1 },
      to: { row: Math.max(1, orderedNormalized.length + 1), column: EXCEL_COLUMNS.length },
    };

    // Add real Discovered Jobs sheet straight from database
    const jobsSheet = workbook.addWorksheet('Discovered Jobs', {
      views: [{ state: 'frozen', ySplit: 1 }],
    });
    jobsSheet.columns = DISCOVERED_JOB_COLUMNS;
    const jHead = jobsSheet.getRow(1);
    jHead.height = 24;
    jHead.eachCell({ includeEmpty: true }, (cell) => {
      cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, name: 'Calibri', size: 11 };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF006399' } };
      cell.alignment = { vertical: 'middle', horizontal: 'left' };
    });
    const jobExportRows = normalizeJobsForExport();
    jobExportRows.forEach((jr, idx) => {
      const row = jobsSheet.addRow(jr);
      row.height = 20;
      row.eachCell({ includeEmpty: true }, (cell) => {
        cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF1E1B19' } };
        cell.border = { bottom: { style: 'thin', color: { argb: 'FFE7D8D3' } } };
        if (idx % 2 === 1) cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF5F9FC' } };
      });
      if (jr.jobUrl) {
        const uCell = row.getCell('jobUrl');
        uCell.value = { text: jr.jobUrl, hyperlink: jr.jobUrl };
        uCell.font = { color: { argb: 'FF006399' }, underline: true, name: 'Calibri', size: 10 };
      }
    });
    jobsSheet.autoFilter = {
      from: { row: 1, column: 1 },
      to: { row: Math.max(1, jobExportRows.length + 1), column: DISCOVERED_JOB_COLUMNS.length },
    };

    if (includeSummary) {
      const summarySheet = workbook.addWorksheet('Dashboard Summary', {
        views: [{ state: 'frozen', ySplit: 1 }],
        pageSetup: {
          orientation: 'portrait',
          fitToPage: true,
          fitToWidth: 1,
          fitToHeight: 1,
          horizontalDpi: 300,
          verticalDpi: 300,
        },
      });
      summarySheet.columns = [
        { header: 'Metric', key: 'metric', width: 34 },
        { header: 'Value', key: 'value', width: 24 },
      ];
      const sHead = summarySheet.getRow(1);
      sHead.height = 24;
      sHead.eachCell({ includeEmpty: true }, (cell) => {
        cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, name: 'Calibri', size: 11 };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF006399' } };
        cell.alignment = { vertical: 'middle', horizontal: 'left' };
      });

      const { metrics, portalBreakdown, domainBreakdown } = buildSummaryMetrics(orderedNormalized);
      metrics.forEach((m) => {
        const r = summarySheet.addRow(m);
        r.eachCell({ includeEmpty: true }, (cell) => {
          cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF1E1B19' } };
          cell.border = { bottom: { style: 'thin', color: { argb: 'FFE7D8D3' } } };
        });
      });

      summarySheet.addRow({});
      const portalHeader = summarySheet.addRow({ metric: 'Job Portal Breakdown', value: 'Applications' });
      portalHeader.height = 22;
      portalHeader.eachCell({ includeEmpty: true }, (cell) => {
        cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, name: 'Calibri', size: 11 };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF9B2F00' } };
      });
      if (portalBreakdown.length === 0) {
        summarySheet.addRow({ metric: 'No applications recorded yet', value: 0 });
      } else {
        portalBreakdown.forEach(({ label, count }) => {
          summarySheet.addRow({ metric: label, value: count });
        });
      }

      summarySheet.addRow({});
      const domainHeader = summarySheet.addRow({ metric: 'Domain Breakdown', value: 'Applications' });
      domainHeader.height = 22;
      domainHeader.eachCell({ includeEmpty: true }, (cell) => {
        cell.font = { bold: true, color: { argb: 'FFFFFFFF' }, name: 'Calibri', size: 11 };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF006399' } };
      });
      if (domainBreakdown.length === 0) {
        summarySheet.addRow({ metric: 'No applications recorded yet', value: 0 });
      } else {
        domainBreakdown.forEach(({ label, count }) => {
          summarySheet.addRow({ metric: label, value: count });
        });
      }
    }

    state.backupsCount = (Number(state.backupsCount) || 0) + 1;
    await saveState();

    const buffer = Buffer.from(await workbook.xlsx.writeBuffer());
    res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    res.setHeader('Content-Disposition', 'attachment; filename="AI_JobApply_Tracker.xlsx"');
    res.setHeader('Content-Length', String(buffer.length));
    res.setHeader('Cache-Control', 'no-store');
    res.setHeader('X-Content-Type-Options', 'nosniff');
    res.send(buffer);
  } catch (err) {
    console.error('Failed to generate Excel workbook:', err);
    res.status(500).json({ error: 'Failed to generate Excel workbook.' });
  }
});

// --- HTML Page Routes ---

async function renderPage(res, slug) {
  const relativePath = PAGE_ROUTES[slug];
  if (!relativePath) {
    res.status(404).send('Page not found');
    return;
  }

  const filePath = path.join(SITE_DIR, relativePath);
  try {
    const rawHtml = await fs.readFile(filePath, 'utf-8');
    const routedHtml = rawHtml
      .replace(HASH_LINK_PATTERN, (_m, targetSlug) => (targetSlug === 'dashboard' ? 'href="/"' : `href="/${targetSlug}"`))
      .replace('</body>', '  <script src="/app-client.js" defer></script>\n</body>');
    res.setHeader('Content-Type', 'text/html; charset=utf-8');
    res.send(routedHtml);
  } catch (err) {
    console.error(`Failed to serve page "${slug}" (${filePath}):`, err);
    res.status(500).send('Failed to load page');
  }
}

app.get('/', (_req, res) => {
  void renderPage(res, 'dashboard');
});

for (const slug of ROUTE_SLUGS) {
  app.get(`/${slug}`, (_req, res) => {
    void renderPage(res, slug);
  });
}

app.use('/assets', express.static(SITE_DIR));

app.use((_req, res) => {
  res.redirect('/');
});

async function bootstrapLiveSourcesIfNeeded() {
  try {
    const liveCount = (state.discoveredJobs || []).filter((j) => j.isLive).length;
    const healthyCount = Object.values(state.sourceHealth || {}).filter((s) => s && s.ok).length;
    if (liveCount >= 10 && healthyCount > 0) return;
    console.log(`[bootstrap] Fetching initial live jobs (current live=${liveCount}, healthy=${healthyCount})...`);
    const result = await discoverJobsForPortals(PORTAL_CATALOG.map((c) => c.name), 0);
    await saveState();
    console.log(`[bootstrap] Saved ${result.newlyAdded.length} new live jobs across ${result.sourceStats.sourcesSucceeded} live sources.`);
  } catch (err) {
    console.error('[bootstrap] Initial live job sync failed:', err?.message || err);
  }
}

await loadState();
app.listen(PORT, HOST, () => {
  console.log(`AI JobApply server listening on http://${HOST}:${PORT}`);
  void bootstrapLiveSourcesIfNeeded();
});
