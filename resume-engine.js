import mammoth from 'mammoth';
import PDFDocument from 'pdfkit';
import { extractText } from 'unpdf';
import {
  AlignmentType,
  BorderStyle,
  Document,
  HeadingLevel,
  Packer,
  Paragraph,
  TextRun,
} from 'docx';

export const DOMAIN_CATALOG = [
  {
    slug: 'full-stack',
    name: 'Full Stack Web Development',
    targetRole: 'Full Stack Software Engineer',
    coreKeywords: ['JavaScript', 'TypeScript', 'React', 'Node.js', 'REST APIs', 'SQL', 'HTML', 'CSS', 'Git', 'MongoDB', 'PostgreSQL', 'Express'],
    bonusKeywords: ['Next.js', 'Docker', 'AWS', 'Redis', 'GraphQL', 'CI/CD', 'Tailwind CSS', 'Testing', 'Microservices', 'Agile'],
    actionVerbs: ['Engineered', 'Architected', 'Implemented', 'Delivered', 'Optimized', 'Integrated'],
    sampleJdSnippet: 'Design and build end-to-end web applications using modern frontend frameworks, scalable Node.js/REST backend APIs, relational/NoSQL databases, and automated CI/CD workflows.',
  },
  {
    slug: 'frontend',
    name: 'Frontend Engineering',
    targetRole: 'Frontend Developer (React)',
    coreKeywords: ['React', 'JavaScript', 'TypeScript', 'HTML', 'CSS', 'Tailwind CSS', 'Redux', 'Next.js', 'Responsive Design', 'Git'],
    bonusKeywords: ['Accessibility', 'Performance', 'Testing', 'Jest', 'Cypress', 'REST APIs', 'GraphQL', 'Vite', 'Webpack', 'UI/UX'],
    actionVerbs: ['Developed', 'Built', 'Refactored', 'Accelerated', 'Designed', 'Collaborated'],
    sampleJdSnippet: 'Build accessible, high-performance user interfaces in React and TypeScript, integrate REST/GraphQL APIs, manage component state, and optimize Core Web Vitals.',
  },
  {
    slug: 'backend',
    name: 'Backend & API Engineering',
    targetRole: 'Backend Software Engineer',
    coreKeywords: ['Node.js', 'Java', 'Python', 'REST APIs', 'SQL', 'PostgreSQL', 'MySQL', 'MongoDB', 'Redis', 'Git'],
    bonusKeywords: ['Microservices', 'Docker', 'Kubernetes', 'Kafka', 'Spring Boot', 'Django', 'FastAPI', 'Express', 'System Design', 'AWS'],
    actionVerbs: ['Designed', 'Scaled', 'Engineered', 'Automated', 'Secured', 'Streamlined'],
    sampleJdSnippet: 'Develop reliable backend services, design RESTful APIs, model scalable databases, tune query performance, and ensure security and high availability.',
  },
  {
    slug: 'data-science',
    name: 'Data Science & Analytics',
    targetRole: 'Data Analyst / Data Scientist',
    coreKeywords: ['Python', 'SQL', 'Pandas', 'NumPy', 'Data Analysis', 'Statistics', 'Power BI', 'Tableau', 'Excel', 'Machine Learning'],
    bonusKeywords: ['Scikit-learn', 'TensorFlow', 'PyTorch', 'ETL', 'Data Visualization', 'A/B Testing', 'BigQuery', 'Spark', 'Git', 'Jupyter'],
    actionVerbs: ['Analyzed', 'Modeled', 'Visualized', 'Forecasted', 'Automated', 'Quantified'],
    sampleJdSnippet: 'Analyze structured and unstructured datasets using Python and SQL, build dashboards and statistical models, and communicate actionable business insights.',
  },
  {
    slug: 'cloud-devops',
    name: 'Cloud, DevOps & SRE',
    targetRole: 'Cloud / DevOps Engineer',
    coreKeywords: ['AWS', 'Docker', 'Kubernetes', 'Linux', 'CI/CD', 'Terraform', 'Git', 'Bash', 'Monitoring', 'Python'],
    bonusKeywords: ['Azure', 'GCP', 'Jenkins', 'GitHub Actions', 'Ansible', 'Prometheus', 'Grafana', 'Nginx', 'Security', 'Networking'],
    actionVerbs: ['Automated', 'Provisioned', 'Deployed', 'Hardened', 'Monitored', 'Reduced'],
    sampleJdSnippet: 'Manage cloud infrastructure with Infrastructure as Code, build automated CI/CD pipelines, orchestrate containers in Kubernetes, and maintain production observability.',
  },
  {
    slug: 'qa-automation',
    name: 'QA & Test Automation',
    targetRole: 'QA Automation Engineer / SDET',
    coreKeywords: ['Selenium', 'Playwright', 'Cypress', 'Java', 'Python', 'JavaScript', 'REST APIs', 'Postman', 'Test Automation', 'Git'],
    bonusKeywords: ['JUnit', 'TestNG', 'Jest', 'Pytest', 'CI/CD', 'SQL', 'Jira', 'Performance Testing', 'JMeter', 'Agile'],
    actionVerbs: ['Validated', 'Automated', 'Verified', 'Executed', 'Identified', 'Improved'],
    sampleJdSnippet: 'Design automated UI and API test suites, integrate regression checks into CI/CD pipelines, track defects, and maintain high software release quality.',
  },
  {
    slug: 'ai-ml',
    name: 'AI & Machine Learning',
    targetRole: 'AI / ML Engineer',
    coreKeywords: ['Python', 'Machine Learning', 'Deep Learning', 'PyTorch', 'TensorFlow', 'NLP', 'LLMs', 'SQL', 'Data Analysis', 'Git'],
    bonusKeywords: ['Scikit-learn', 'Transformers', 'RAG', 'FastAPI', 'Docker', 'AWS', 'Pandas', 'NumPy', 'Vector Databases', 'MLOps'],
    actionVerbs: ['Trained', 'Evaluated', 'Deployed', 'Fine-tuned', 'Engineered', 'Improved'],
    sampleJdSnippet: 'Build, evaluate, and deploy machine learning and LLM-powered workflows in Python with strong foundations in data preprocessing, experimentation, and production APIs.',
  },
  {
    slug: 'mobile',
    name: 'Mobile App Development',
    targetRole: 'Mobile Application Developer',
    coreKeywords: ['React Native', 'Flutter', 'Kotlin', 'Swift', 'Android', 'iOS', 'JavaScript', 'TypeScript', 'REST APIs', 'Git'],
    bonusKeywords: ['Firebase', 'Dart', 'Java', 'GraphQL', 'CI/CD', 'Testing', 'Redux', 'SQLite', 'Performance', 'UI/UX'],
    actionVerbs: ['Developed', 'Published', 'Optimized', 'Integrated', 'Debugged', 'Delivered'],
    sampleJdSnippet: 'Build responsive cross-platform or native mobile applications, integrate backend APIs, optimize battery and frame performance, and ship reliable app releases.',
  },
  {
    slug: 'product-analyst',
    name: 'Product & Business Analyst',
    targetRole: 'Business / Product Analyst',
    coreKeywords: ['SQL', 'Excel', 'Data Analysis', 'Product Management', 'Agile', 'Jira', 'Requirements Gathering', 'Tableau', 'Power BI', 'Stakeholder Management'],
    bonusKeywords: ['A/B Testing', 'Python', 'Figma', 'User Research', 'KPIs', 'Roadmapping', 'Scrum', 'Communication', 'CRM', 'Analytics'],
    actionVerbs: ['Defined', 'Prioritized', 'Analyzed', 'Coordinated', 'Presented', 'Accelerated'],
    sampleJdSnippet: 'Translate business goals into clear product requirements, analyze KPIs with SQL and BI tools, run A/B experiments, and partner with engineering and design teams.',
  },
];

const SKILL_TAXONOMY = [
  { name: 'JavaScript', patterns: [/\bjavascript\b/i, /\bjs\b/i] },
  { name: 'TypeScript', patterns: [/\btypescript\b/i, /\bts\b/i] },
  { name: 'React', patterns: [/\breact(?:\.js|js)?\b/i] },
  { name: 'React Native', patterns: [/\breact[\s-]?native\b/i] },
  { name: 'Next.js', patterns: [/\bnext(?:\.js|js)\b/i] },
  { name: 'Vue.js', patterns: [/\bvue(?:\.js|js)?\b/i] },
  { name: 'Angular', patterns: [/\bangular(?:\.js|js)?\b/i] },
  { name: 'Node.js', patterns: [/\bnode(?:\.js|js)?\b/i] },
  { name: 'Express', patterns: [/\bexpress(?:\.js|js)?\b/i] },
  { name: 'HTML', patterns: [/\bhtml5?\b/i] },
  { name: 'CSS', patterns: [/\bcss3?\b/i] },
  { name: 'Tailwind CSS', patterns: [/\btailwind(?:\s*css)?\b/i] },
  { name: 'Redux', patterns: [/\bredux\b/i] },
  { name: 'Vite', patterns: [/\bvite\b/i] },
  { name: 'Webpack', patterns: [/\bwebpack\b/i] },
  { name: 'Responsive Design', patterns: [/\bresponsive(?:\s+design|\s+ui|\s+web)?\b/i] },
  { name: 'Accessibility', patterns: [/\baccessibility\b/i, /\ba11y\b/i, /\bwcag\b/i] },
  { name: 'UI/UX', patterns: [/\bui\s*\/?\s*ux\b/i] },
  { name: 'Figma', patterns: [/\bfigma\b/i] },
  { name: 'Python', patterns: [/\bpython\b/i] },
  { name: 'Java', patterns: [/\bjava\b(?!script)/i] },
  { name: 'C++', patterns: [/\bc\+\+/i] },
  { name: 'C#', patterns: [/\bc#\b/i, /\bcsharp\b/i] },
  { name: 'Go', patterns: [/\bgolang\b/i] },
  { name: 'Ruby', patterns: [/\bruby\b/i, /\brails\b/i] },
  { name: 'PHP', patterns: [/\bphp\b/i] },
  { name: 'Spring Boot', patterns: [/\bspring(?:\s*boot)?\b/i] },
  { name: 'Django', patterns: [/\bdjango\b/i] },
  { name: 'Flask', patterns: [/\bflask\b/i] },
  { name: 'FastAPI', patterns: [/\bfast[\s-]?api\b/i] },
  { name: 'REST APIs', patterns: [/\brest(?:\s*ful)?\s*apis?\b/i, /\bweb\s*apis?\b/i, /\bapi\s*development\b/i, /\bapis?\b/i] },
  { name: 'GraphQL', patterns: [/\bgraphql\b/i] },
  { name: 'Microservices', patterns: [/\bmicro[\s-]?services?\b/i] },
  { name: 'System Design', patterns: [/\bsystem\s*design\b/i, /\bdistributed\s*systems?\b/i] },
  { name: 'SQL', patterns: [/\bsql\b/i] },
  { name: 'PostgreSQL', patterns: [/\bpostgres(?:ql)?\b/i] },
  { name: 'MySQL', patterns: [/\bmysql\b/i] },
  { name: 'SQLite', patterns: [/\bsqlite\b/i] },
  { name: 'MongoDB', patterns: [/\bmongo(?:db)?\b/i] },
  { name: 'Redis', patterns: [/\bredis\b/i] },
  { name: 'Kafka', patterns: [/\bkafka\b/i] },
  { name: 'Prisma', patterns: [/\bprisma\b/i] },
  { name: 'Firebase', patterns: [/\bfirebase\b/i] },
  { name: 'Git', patterns: [/\bgit(?:hub|lab)?\b/i] },
  { name: 'GitHub Actions', patterns: [/\bgithub\s*actions\b/i] },
  { name: 'Docker', patterns: [/\bdocker\b/i, /\bcontainers?\b/i] },
  { name: 'Kubernetes', patterns: [/\bkubernetes\b/i, /\bk8s\b/i] },
  { name: 'AWS', patterns: [/\baws\b/i, /\bamazon\s*web\s*services\b/i] },
  { name: 'Azure', patterns: [/\bazure\b/i] },
  { name: 'GCP', patterns: [/\bgcp\b/i, /\bgoogle\s*cloud\b/i] },
  { name: 'Linux', patterns: [/\blinux\b/i, /\bubuntu\b/i] },
  { name: 'Bash', patterns: [/\bbash\b/i, /\bshell\s*script/i] },
  { name: 'Terraform', patterns: [/\bterraform\b/i, /\biac\b/i] },
  { name: 'Ansible', patterns: [/\bansible\b/i] },
  { name: 'Jenkins', patterns: [/\bjenkins\b/i] },
  { name: 'CI/CD', patterns: [/\bci\s*\/?\s*cd\b/i, /\bcontinuous\s*integration\b/i] },
  { name: 'Nginx', patterns: [/\bnginx\b/i] },
  { name: 'Monitoring', patterns: [/\bmonitoring\b/i, /\bobservability\b/i] },
  { name: 'Prometheus', patterns: [/\bprometheus\b/i] },
  { name: 'Grafana', patterns: [/\bgrafana\b/i] },
  { name: 'Networking', patterns: [/\bnetworking\b/i, /\btcp\/ip\b/i, /\bdns\b/i] },
  { name: 'Security', patterns: [/\bsecurity\b/i, /\boauth\b/i, /\bjwt\b/i, /\biam\b/i] },
  { name: 'Performance', patterns: [/\bperformance\b/i, /\bcore\s*web\s*vitals\b/i, /\boptimi[sz]ation\b/i] },
  { name: 'Testing', patterns: [/\bunit\s*test/i, /\bintegration\s*test/i, /\btesting\b/i, /\btdd\b/i] },
  { name: 'Test Automation', patterns: [/\btest\s*automation\b/i, /\bautomated\s*testing\b/i, /\bqa\s*automation\b/i] },
  { name: 'Selenium', patterns: [/\bselenium\b/i] },
  { name: 'Playwright', patterns: [/\bplaywright\b/i] },
  { name: 'Cypress', patterns: [/\bcypress\b/i] },
  { name: 'Jest', patterns: [/\bjest\b/i] },
  { name: 'JUnit', patterns: [/\bjunit\b/i] },
  { name: 'TestNG', patterns: [/\btestng\b/i] },
  { name: 'Pytest', patterns: [/\bpytest\b/i] },
  { name: 'Postman', patterns: [/\bpostman\b/i] },
  { name: 'JMeter', patterns: [/\bjmeter\b/i] },
  { name: 'Performance Testing', patterns: [/\bload\s*test/i, /\bperformance\s*test/i] },
  { name: 'Machine Learning', patterns: [/\bmachine\s*learning\b/i, /\bml\b/i] },
  { name: 'Deep Learning', patterns: [/\bdeep\s*learning\b/i, /\bneural\s*network/i] },
  { name: 'NLP', patterns: [/\bnlp\b/i, /\bnatural\s*language\s*processing\b/i] },
  { name: 'LLMs', patterns: [/\bllms?\b/i, /\blarge\s*language\s*model/i, /\bgenerative\s*ai\b/i, /\bgenai\b/i] },
  { name: 'RAG', patterns: [/\brag\b/i, /\bretrieval[\s-]?augmented\b/i] },
  { name: 'Transformers', patterns: [/\btransformers?\b/i, /\bhugging\s*face\b/i] },
  { name: 'Vector Databases', patterns: [/\bvector\s*database/i, /\bpinecone\b/i, /\bchroma\b/i, /\bpgvector\b/i] },
  { name: 'MLOps', patterns: [/\bmlops\b/i, /\bmlflow\b/i] },
  { name: 'PyTorch', patterns: [/\bpytorch\b/i] },
  { name: 'TensorFlow', patterns: [/\btensorflow\b/i, /\bkeras\b/i] },
  { name: 'Scikit-learn', patterns: [/\bscikit[\s-]?learn\b/i, /\bsklearn\b/i] },
  { name: 'Pandas', patterns: [/\bpandas\b/i] },
  { name: 'NumPy', patterns: [/\bnumpy\b/i] },
  { name: 'Data Analysis', patterns: [/\bdata\s*analysis\b/i, /\bdata\s*analytics\b/i] },
  { name: 'Data Visualization', patterns: [/\bdata\s*visualization\b/i, /\bmatplotlib\b/i, /\bseaborn\b/i] },
  { name: 'Statistics', patterns: [/\bstatistics\b/i, /\bstatistical\b/i, /\bprobability\b/i] },
  { name: 'ETL', patterns: [/\betl\b/i, /\bdata\s*pipeline/i] },
  { name: 'Spark', patterns: [/\bapache\s*spark\b/i, /\bpyspark\b/i] },
  { name: 'BigQuery', patterns: [/\bbigquery\b/i] },
  { name: 'Jupyter', patterns: [/\bjupyter\b/i] },
  { name: 'Power BI', patterns: [/\bpower\s*bi\b/i] },
  { name: 'Tableau', patterns: [/\btableau\b/i] },
  { name: 'Excel', patterns: [/\bexcel\b/i, /\bpivot\s*table/i, /\bvlookup\b/i] },
  { name: 'A/B Testing', patterns: [/\ba\/b\s*test/i, /\bexperimentation\b/i] },
  { name: 'Analytics', patterns: [/\banalytics\b/i, /\bgoogle\s*analytics\b/i] },
  { name: 'Flutter', patterns: [/\bflutter\b/i] },
  { name: 'Dart', patterns: [/\bdart\b/i] },
  { name: 'Kotlin', patterns: [/\bkotlin\b/i] },
  { name: 'Swift', patterns: [/\bswift\b/i, /\bswiftui\b/i] },
  { name: 'Android', patterns: [/\bandroid\b/i] },
  { name: 'iOS', patterns: [/\bios\b/i] },
  { name: 'Product Management', patterns: [/\bproduct\s*management\b/i, /\bproduct\s*owner\b/i] },
  { name: 'Requirements Gathering', patterns: [/\brequirements?\s*gathering\b/i, /\bbrd\b/i, /\bprd\b/i, /\buser\s*stories\b/i] },
  { name: 'Stakeholder Management', patterns: [/\bstakeholder\b/i] },
  { name: 'User Research', patterns: [/\buser\s*research\b/i] },
  { name: 'Roadmapping', patterns: [/\broadmap/i] },
  { name: 'KPIs', patterns: [/\bkpis?\b/i, /\bokrs?\b/i, /\bmetrics\b/i] },
  { name: 'Agile', patterns: [/\bagile\b/i] },
  { name: 'Scrum', patterns: [/\bscrum\b/i] },
  { name: 'Jira', patterns: [/\bjira\b/i] },
  { name: 'CRM', patterns: [/\bcrm\b/i, /\bsalesforce\b/i] },
  { name: 'Communication', patterns: [/\bcommunication\b/i, /\bpresentation/i] },
  { name: 'DSA', patterns: [/\bdsa\b/i, /\bdata\s*structures?\b/i, /\balgorithms?\b/i] },
  { name: 'Cloud', patterns: [/\bcloud\b/i] },
];

const ACTION_VERB_REGEX = /\b(built|developed|engineered|designed|architected|implemented|delivered|optimized|improved|reduced|increased|automated|deployed|scaled|led|managed|analyzed|created|launched|migrated|integrated|tested|validated|streamlined|accelerated|authored|maintained|resolved)\b/i;

export function getDomainBySlug(slug) {
  const norm = String(slug || '').trim().toLowerCase();
  return DOMAIN_CATALOG.find((d) => d.slug === norm || d.name.toLowerCase() === norm) || DOMAIN_CATALOG[0];
}

export function extractSkillsFromText(text = '') {
  const content = String(text || '');
  if (!content.trim()) return [];
  const found = [];
  for (const item of SKILL_TAXONOMY) {
    if (item.patterns.some((rx) => rx.test(content))) {
      found.push(item.name);
    }
  }
  return found;
}

export async function extractTextFromBuffer(buffer, filename = '') {
  const ext = String(filename || '').toLowerCase().split('.').pop();
  const warnings = [];
  try {
    if (ext === 'pdf') {
      const result = await extractText(new Uint8Array(buffer), { mergePages: true });
      const text = typeof result?.text === 'string'
        ? result.text
        : Array.isArray(result?.text)
          ? result.text.join('\n')
          : '';
      return { text: text.trim(), parser: 'unpdf', warnings };
    }
    if (ext === 'docx') {
      const result = await mammoth.extractRawText({ buffer });
      if (Array.isArray(result?.messages) && result.messages.length) {
        warnings.push(...result.messages.slice(0, 3).map((m) => m.message || String(m)));
      }
      return { text: String(result?.value || '').trim(), parser: 'mammoth', warnings };
    }
    return { text: buffer.toString('utf-8').trim(), parser: 'plain-text', warnings };
  } catch (err) {
    warnings.push(`Could not fully parse ${ext || 'file'} binary (${err?.message || 'unknown error'}). Paste resume text for best accuracy.`);
    return { text: '', parser: `${ext || 'unknown'}-failed`, warnings };
  }
}

function splitCleanLines(rawText = '') {
  return String(rawText || '')
    .replace(/\r\n/g, '\n')
    .replace(/\r/g, '\n')
    .split('\n')
    .map((line) => line.replace(/[\u2022\u25CF\u25AA\u25E6\uF0B7]/g, '-').replace(/\s+/g, ' ').trim())
    .filter(Boolean);
}

function detectSectionKey(line) {
  const clean = line.replace(/[:\-–—_]+$/g, '').trim().toLowerCase();
  if (clean.length > 40) return null;
  if (/^(professional\s+)?summary$|^profile$|^objective$|^about(\s+me)?$/i.test(clean)) return 'summary';
  if (/^(technical\s+)?skills$|^core\s+competencies$|^technologies$|^tech\s+stack$/i.test(clean)) return 'skills';
  if (/^(work\s+|professional\s+)?experience$|^employment(\s+history)?$|^internships?$/i.test(clean)) return 'experience';
  if (/^(key\s+|academic\s+|personal\s+)?projects?$/i.test(clean)) return 'projects';
  if (/^education$|^academic(\s+background)?$|^qualifications?$/i.test(clean)) return 'education';
  if (/^certifications?$|^certificates?$|^licenses?$/i.test(clean)) return 'certifications';
  if (/^achievements?$|^awards?$|^honors?$/i.test(clean)) return 'achievements';
  return null;
}

export function parseCandidateProfile(rawText = '', fallbackEmail = '') {
  const text = String(rawText || '').trim();
  const lines = splitCleanLines(text);

  const emailMatch = text.match(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/i);
  const phoneMatch = text.match(/(?:\+?\d{1,3}[\s.-]?)?(?:\(?\d{3,5}\)?[\s.-]?)\d{3,4}[\s.-]?\d{3,4}/);
  const linkedinMatch = text.match(/https?:\/\/(?:www\.)?linkedin\.com\/in\/[^\s|,)]+/i);
  const githubMatch = text.match(/https?:\/\/(?:www\.)?github\.com\/[^\s|,)]+/i);

  let fullName = '';
  for (const line of lines.slice(0, 5)) {
    if (/@|http|www\.|\+?\d{5,}/i.test(line)) continue;
    if (detectSectionKey(line)) continue;
    if (line.length >= 3 && line.length <= 52 && /^[a-zA-Z][a-zA-Z.\s'-]+$/.test(line)) {
      fullName = line;
      break;
    }
  }

  let totalExperience = '';
  const yrsMatch = text.match(/(\d+(?:\.\d+)?)\+?\s*(?:years?|yrs?)(?:\s+of)?\s+(?:experience|exp)/i);
  if (yrsMatch) {
    totalExperience = `${yrsMatch[1]} year${yrsMatch[1] === '1' ? '' : 's'}`;
  } else if (/\bfresher\b|\bentry[\s-]level\b|\bgraduate\b|\bintern\b/i.test(text)) {
    totalExperience = 'Fresher / 0–1 year';
  }

  const sections = {
    summary: [],
    skills: [],
    experience: [],
    projects: [],
    education: [],
    certifications: [],
    achievements: [],
  };

  let current = null;
  for (const line of lines) {
    const detected = detectSectionKey(line);
    if (detected) {
      current = detected;
      continue;
    }
    if (current && sections[current]) {
      sections[current].push(line.replace(/^[-*]\s*/, '').trim());
    }
  }

  // Fallback extraction if resume had no explicit section headings.
  if (sections.experience.length === 0 && lines.length > 0) {
    const bulletLines = lines.filter((l) => /^[-*]/.test(l) || ACTION_VERB_REGEX.test(l));
    sections.experience = bulletLines.slice(0, 10).map((l) => l.replace(/^[-*]\s*/, '').trim());
  }
  if (sections.education.length === 0) {
    sections.education = lines.filter((l) => /\b(b\.?tech|b\.?e\.?|b\.?sc|bca|m\.?tech|m\.?sc|mca|mba|bachelor|master|university|college|institute)\b/i.test(l)).slice(0, 4);
  }

  const skills = extractSkillsFromText(text);
  const wordCount = text ? text.split(/\s+/).filter(Boolean).length : 0;

  return {
    fullName,
    email: emailMatch ? emailMatch[0] : (fallbackEmail || ''),
    phone: phoneMatch ? phoneMatch[0].trim() : '',
    links: [linkedinMatch?.[0], githubMatch?.[0]].filter(Boolean),
    totalExperience,
    skills,
    sections,
    wordCount,
  };
}

export function classifyJobDomain(job = {}) {
  const haystack = `${job.role || ''} ${(Array.isArray(job.skills) ? job.skills.join(' ') : '')} ${job.company || ''}`;
  let bestSlug = 'full-stack';
  let bestScore = -1;
  for (const d of DOMAIN_CATALOG) {
    let score = 0;
    const roleLower = String(job.role || '').toLowerCase();
    for (const kw of d.coreKeywords) {
      if (new RegExp(`\\b${kw.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\b`, 'i').test(haystack)) {
        score += 3;
      }
    }
    for (const kw of d.bonusKeywords) {
      if (new RegExp(`\\b${kw.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')}\\b`, 'i').test(haystack)) {
        score += 1;
      }
    }
    if (d.slug === 'frontend' && /\b(frontend|front[\s-]?end|react|ui\b|web\s+platform)\b/i.test(roleLower)) score += 6;
    if (d.slug === 'backend' && /\b(backend|back[\s-]?end|api\b|java|spring|systems)\b/i.test(roleLower)) score += 6;
    if (d.slug === 'full-stack' && /\b(full[\s-]?stack|software\s+engineer|sde|application\s+developer)\b/i.test(roleLower)) score += 4;
    if (d.slug === 'data-science' && /\b(data\s+scientist|data\s+analyst|bi\s+analyst|analytics)\b/i.test(roleLower)) score += 8;
    if (d.slug === 'cloud-devops' && /\b(devops|sre|cloud|infrastructure|platform\s+engineer|site\s+reliability)\b/i.test(roleLower)) score += 8;
    if (d.slug === 'qa-automation' && /\b(qa\b|sdet|test\s+automation|quality\s+assurance)\b/i.test(roleLower)) score += 8;
    if (d.slug === 'ai-ml' && /\b(ai\b|ml\b|machine\s+learning|llm|nlp|deep\s+learning)\b/i.test(roleLower)) score += 8;
    if (d.slug === 'mobile' && /\b(mobile|android|ios|flutter|react\s+native|kotlin|swift)\b/i.test(roleLower)) score += 8;
    if (d.slug === 'product-analyst' && /\b(product\s+analyst|business\s+analyst|product\s+manager|associate\s+product)\b/i.test(roleLower)) score += 8;

    if (score > bestScore) {
      bestScore = score;
      bestSlug = d.slug;
    }
  }
  return bestSlug;
}

export function computeJdSimilarity(job = {}, { domainSlug = '', resumeSkills = [], customJd = '' } = {}) {
  const jobDomainSlug = job.domainSlug || classifyJobDomain(job);
  const jobDomain = getDomainBySlug(jobDomainSlug);
  const targetDomain = domainSlug ? getDomainBySlug(domainSlug) : null;

  const jobSkillSet = new Set([
    ...(Array.isArray(job.skills) ? job.skills : []),
    ...extractSkillsFromText(`${job.role || ''} ${job.jdSummary || ''}`),
  ].map((s) => s.toLowerCase()));

  const resumeSkillList = Array.isArray(resumeSkills) ? resumeSkills : [];
  const resumeSkillSet = new Set(resumeSkillList.map((s) => s.toLowerCase()));

  const matchedSkills = [];
  for (const s of resumeSkillList) {
    if (jobSkillSet.has(s.toLowerCase())) {
      matchedSkills.push(s);
    }
  }

  // Domain alignment score (0..100)
  let domainScore = 60;
  let domainAligned = true;
  if (targetDomain) {
    if (jobDomainSlug === targetDomain.slug) {
      domainScore = 98;
      domainAligned = true;
    } else if (
      (targetDomain.slug === 'full-stack' && (jobDomainSlug === 'frontend' || jobDomainSlug === 'backend')) ||
      ((targetDomain.slug === 'frontend' || targetDomain.slug === 'backend') && jobDomainSlug === 'full-stack')
    ) {
      domainScore = 78;
      domainAligned = false;
    } else if (
      (targetDomain.slug === 'ai-ml' && jobDomainSlug === 'data-science') ||
      (targetDomain.slug === 'data-science' && jobDomainSlug === 'ai-ml')
    ) {
      domainScore = 80;
      domainAligned = false;
    } else {
      domainScore = 36;
      domainAligned = false;
    }
  }

  // Skill overlap score (0..100)
  const denom = Math.max(1, jobSkillSet.size);
  const overlapRatio = matchedSkills.length / denom;
  const skillScore = resumeSkillList.length > 0
    ? Math.min(100, Math.round(overlapRatio * 100))
    : (targetDomain && domainAligned ? 72 : 52);

  // Custom JD similarity score (optional)
  let jdScore = skillScore;
  if (customJd && customJd.trim().length > 15) {
    const customSkills = extractSkillsFromText(customJd);
    if (customSkills.length > 0) {
      const hits = customSkills.filter((cs) => jobSkillSet.has(cs.toLowerCase()) || resumeSkillSet.has(cs.toLowerCase())).length;
      jdScore = Math.min(100, Math.round((hits / customSkills.length) * 100));
    }
  }

  const finalScore = customJd && customJd.trim().length > 15
    ? Math.round(domainScore * 0.40 + skillScore * 0.35 + jdScore * 0.25)
    : Math.round(domainScore * 0.55 + skillScore * 0.45);

  return {
    jdMatchScore: Math.max(25, Math.min(99, finalScore)),
    matchedSkills,
    domainAligned,
    domainSlug: jobDomainSlug,
    domainName: jobDomain.name,
  };
}

function buildSlugFile(baseName, domainSlug) {
  const cleanBase = String(baseName || 'Candidate')
    .replace(/[^a-zA-Z0-9]+/g, '_')
    .replace(/^_+|_+$/g, '')
    .slice(0, 28) || 'Candidate';
  const cleanDomain = String(domainSlug || 'general')
    .replace(/[^a-z0-9]+/gi, '_')
    .replace(/^_+|_+$/g, '');
  return `${cleanBase}_${cleanDomain}_ATS.docx`;
}

export function buildAtsTailoredResume({
  rawText = '',
  profile = {},
  domainSlug = 'full-stack',
  customJd = '',
  existingResumeName = '',
  versionNumber = 1,
}) {
  const domain = getDomainBySlug(domainSlug);
  const parsed = rawText ? parseCandidateProfile(rawText, profile.email) : {
    fullName: profile.fullName || '',
    email: profile.email || '',
    phone: profile.phone || '',
    links: Array.isArray(profile.links) ? profile.links : [],
    totalExperience: profile.totalExperience || '',
    skills: Array.isArray(profile.skills) ? profile.skills : [],
    sections: {
      summary: [],
      skills: [],
      experience: [],
      projects: [],
      education: [],
      certifications: [],
      achievements: [],
    },
    wordCount: 0,
  };

  // Merge user-edited verified profile fields cleanly (truthful overrides).
  const fullName = (profile.fullName || parsed.fullName || '').trim();
  const email = (profile.email || parsed.email || '').trim();
  const phone = (profile.phone || parsed.phone || '').trim();
  const links = parsed.links || [];
  const totalExperience = (profile.totalExperience || parsed.totalExperience || '').trim();

  const manualSkills = Array.isArray(profile.skills)
    ? profile.skills
    : String(profile.skills || '').split(/[,;|]+/).map((s) => s.trim()).filter(Boolean);
  const verifiedSkillMap = new Map();
  for (const s of [...parsed.skills, ...manualSkills]) {
    if (s && !verifiedSkillMap.has(s.toLowerCase())) {
      verifiedSkillMap.set(s.toLowerCase(), s);
    }
  }
  const verifiedSkills = Array.from(verifiedSkillMap.values());

  // Target keywords come from the chosen domain + any pasted Job Description.
  const jdSkills = customJd && customJd.trim() ? extractSkillsFromText(customJd) : [];
  const targetKeywords = [];
  const seenKw = new Set();
  for (const kw of [...jdSkills, ...domain.coreKeywords, ...domain.bonusKeywords]) {
    if (!seenKw.has(kw.toLowerCase())) {
      seenKw.add(kw.toLowerCase());
      targetKeywords.push(kw);
    }
  }

  const matchedKeywords = targetKeywords.filter((kw) => verifiedSkillMap.has(kw.toLowerCase()));
  const missingCore = domain.coreKeywords.filter((kw) => !verifiedSkillMap.has(kw.toLowerCase()));
  const missingJd = jdSkills.filter((kw) => !verifiedSkillMap.has(kw.toLowerCase()));
  const missingKeywords = Array.from(new Set([...missingJd, ...missingCore])).slice(0, 12);

  // Reorder verified skills so domain/JD-matched skills appear first for ATS scanners.
  const matchedLower = new Set(matchedKeywords.map((k) => k.toLowerCase()));
  const prioritizedSkills = [
    ...matchedKeywords,
    ...verifiedSkills.filter((s) => !matchedLower.has(s.toLowerCase())),
  ];

  // Calculate JD/Domain Match Score (truthful — based strictly on verified keywords present).
  const coreHits = domain.coreKeywords.filter((kw) => verifiedSkillMap.has(kw.toLowerCase())).length;
  const bonusHits = domain.bonusKeywords.filter((kw) => verifiedSkillMap.has(kw.toLowerCase())).length;
  const domainCoreRatio = coreHits / Math.max(1, domain.coreKeywords.length);
  const domainBonusRatio = bonusHits / Math.max(1, domain.bonusKeywords.length);
  let jdMatchScore = Math.round((domainCoreRatio * 75) + (domainBonusRatio * 25));
  if (jdSkills.length > 0) {
    const jdHits = jdSkills.filter((kw) => verifiedSkillMap.has(kw.toLowerCase())).length;
    const jdRatio = jdHits / jdSkills.length;
    jdMatchScore = Math.round((jdRatio * 55) + (domainCoreRatio * 35) + (domainBonusRatio * 10));
  }
  jdMatchScore = Math.max(verifiedSkills.length ? 20 : 10, Math.min(98, jdMatchScore));

  // Build truthful, ATS-friendly summary using ONLY verified facts.
  const expPhrase = totalExperience ? `${totalExperience} of experience` : 'hands-on project and engineering experience';
  const topMatchedStr = prioritizedSkills.slice(0, 6).join(', ');
  const summaryText = topMatchedStr
    ? `Results-driven ${domain.targetRole} candidate targeting ${domain.name} roles, with ${expPhrase} across ${topMatchedStr}. Focused on delivering clean, reliable, and measurable outcomes aligned with role requirements.`
    : `Motivated ${domain.targetRole} candidate targeting ${domain.name} roles, focused on building reliable solutions and continuously advancing core technical expertise.`;

  // Clean & standardize experience bullets without fabricating metrics or employers.
  const rawExpLines = parsed.sections.experience.length > 0
    ? parsed.sections.experience
    : splitCleanLines(rawText).filter((l) => l.length > 25 && !/@|https?:\/\//i.test(l) && !detectSectionKey(l)).slice(0, 6);

  const normalizedExp = rawExpLines.slice(0, 12).map((line, idx) => {
    const trimmed = line.replace(/^[-*•\d.)]+\s*/, '').trim();
    if (!trimmed) return '';
    // Keep job title/company/date lines as-is; ensure bullet lines start cleanly.
    const looksLikeRoleHeader = /\b(20\d{2}|present|current|intern|engineer|developer|analyst|manager|associate)\b/i.test(trimmed) && trimmed.length < 75 && !ACTION_VERB_REGEX.test(trimmed.split(' ')[0]);
    if (looksLikeRoleHeader) return trimmed;
    const firstWord = trimmed.split(' ')[0];
    if (ACTION_VERB_REGEX.test(firstWord)) {
      return trimmed.charAt(0).toUpperCase() + trimmed.slice(1);
    }
    const verb = domain.actionVerbs[idx % domain.actionVerbs.length];
    return `${verb}: ${trimmed}`;
  }).filter(Boolean);

  const hasQuantifiedMetrics = /\b\d+%|\$\d+|\₹\d+|\b\d+\+\s*(?:users|apis|projects|tests|ms|x)\b|\breduced\b.+\d+/i.test(rawText);
  const actionVerbMatches = (rawText.match(new RegExp(ACTION_VERB_REGEX.source, 'gi')) || []).length;

  const atsChecks = [
    { label: 'Contact details (Name & Email)', passed: Boolean(fullName && email) },
    { label: 'Standard ATS single-column headings', passed: true },
    { label: 'Domain-targeted professional summary', passed: Boolean(summaryText) },
    { label: 'Verified skills prioritized for ATS', passed: prioritizedSkills.length >= 3 },
    { label: 'Experience / project lines parsed', passed: normalizedExp.length > 0 || parsed.sections.projects.length > 0 },
    { label: 'Education section detected', passed: parsed.sections.education.length > 0 },
    { label: 'Quantified impact metrics included', passed: hasQuantifiedMetrics },
    { label: 'Strong action verbs used', passed: actionVerbMatches >= 2 || normalizedExp.length >= 2 },
  ];
  const passedCount = atsChecks.filter((c) => c.passed).length;
  const atsScore = Math.round((passedCount / atsChecks.length) * 100);

  const suggestions = [];
  if (missingKeywords.length > 0) {
    suggestions.push(`Only add if truthful: these ${domain.name} / JD keywords were not found in your resume — ${missingKeywords.slice(0, 8).join(', ')}.`);
  }
  if (!hasQuantifiedMetrics) {
    suggestions.push('Add measurable outcomes where truthful (e.g., load time reduced by 30%, 5+ REST APIs shipped, or 95% test coverage).');
  }
  if (!fullName || !email) {
    suggestions.push('Complete your Full Name and Email in the Verified Candidate Profile so ATS headers parse accurately.');
  }
  if (parsed.sections.education.length === 0) {
    suggestions.push('Include your Degree, University, and Graduation Year under the Education heading.');
  }
  if (!phone) {
    suggestions.push('Add a phone number to your contact header for recruiter callbacks.');
  }

  const headerContact = [email, phone, ...links].filter(Boolean).join(' | ');
  const textBlocks = [
    fullName || 'CANDIDATE NAME',
    headerContact,
    '',
    'TARGET DOMAIN',
    `${domain.targetRole} — ${domain.name}`,
    '',
    'PROFESSIONAL SUMMARY',
    summaryText,
    '',
    'TECHNICAL & CORE SKILLS',
    prioritizedSkills.length ? prioritizedSkills.join(' | ') : 'Add verified skills in your candidate profile.',
  ];

  if (normalizedExp.length > 0) {
    textBlocks.push('', 'EXPERIENCE & HIGHLIGHTS', ...normalizedExp.map((l) => `- ${l}`));
  }
  if (parsed.sections.projects.length > 0) {
    textBlocks.push('', 'PROJECTS', ...parsed.sections.projects.slice(0, 8).map((l) => `- ${l}`));
  }
  if (parsed.sections.education.length > 0) {
    textBlocks.push('', 'EDUCATION', ...parsed.sections.education.slice(0, 5));
  }
  if (parsed.sections.certifications.length > 0) {
    textBlocks.push('', 'CERTIFICATIONS', ...parsed.sections.certifications.slice(0, 6).map((l) => `- ${l}`));
  }

  const baseName = fullName || (existingResumeName ? existingResumeName.replace(/\.[^.]+$/, '') : 'Candidate');
  const fileBase = buildSlugFile(baseName, domain.slug);
  const tailoredFilename = versionNumber > 1 ? fileBase.replace(/\.docx$/, `_v${versionNumber}.docx`) : fileBase;

  return {
    name: tailoredFilename,
    domainSlug: domain.slug,
    domainName: domain.name,
    targetRole: domain.targetRole,
    atsScore,
    jdMatchScore,
    matchedKeywords,
    missingKeywords,
    suggestions,
    atsChecks,
    summaryText,
    prioritizedSkills,
    sections: {
      fullName: fullName || 'Candidate',
      contactLine: headerContact,
      summary: summaryText,
      skills: prioritizedSkills,
      experience: normalizedExp,
      projects: parsed.sections.projects.slice(0, 8),
      education: parsed.sections.education.slice(0, 5),
      certifications: parsed.sections.certifications.slice(0, 6),
    },
    atsText: textBlocks.join('\n'),
  };
}

export async function generateAtsDocxBuffer(resumeVersion) {
  const sec = resumeVersion?.sections || {};
  const children = [];

  children.push(
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 60 },
      children: [
        new TextRun({
          text: String(sec.fullName || 'Candidate'),
          bold: true,
          size: 32,
          font: 'Calibri',
          color: '1E1B19',
        }),
      ],
    })
  );

  if (resumeVersion?.targetRole) {
    children.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 40 },
        children: [
          new TextRun({
            text: `${resumeVersion.targetRole} | ${resumeVersion.domainName || ''}`,
            bold: true,
            size: 21,
            font: 'Calibri',
            color: '9B2F00',
          }),
        ],
      })
    );
  }

  if (sec.contactLine) {
    children.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 180 },
        children: [
          new TextRun({
            text: String(sec.contactLine),
            size: 19,
            font: 'Calibri',
            color: '59413A',
          }),
        ],
      })
    );
  }

  function addSectionHeading(title) {
    children.push(
      new Paragraph({
        heading: HeadingLevel.HEADING_2,
        spacing: { before: 180, after: 80 },
        border: {
          bottom: {
            color: '9B2F00',
            space: 3,
            style: BorderStyle.SINGLE,
            size: 6,
          },
        },
        children: [
          new TextRun({
            text: title,
            bold: true,
            size: 22,
            font: 'Calibri',
            color: '1E1B19',
          }),
        ],
      })
    );
  }

  if (sec.summary) {
    addSectionHeading('PROFESSIONAL SUMMARY');
    children.push(
      new Paragraph({
        spacing: { after: 80 },
        children: [
          new TextRun({
            text: String(sec.summary),
            size: 20,
            font: 'Calibri',
          }),
        ],
      })
    );
  }

  if (Array.isArray(sec.skills) && sec.skills.length > 0) {
    addSectionHeading('TECHNICAL & CORE SKILLS');
    children.push(
      new Paragraph({
        spacing: { after: 80 },
        children: [
          new TextRun({
            text: sec.skills.join('  •  '),
            size: 20,
            font: 'Calibri',
          }),
        ],
      })
    );
  }

  if (Array.isArray(sec.experience) && sec.experience.length > 0) {
    addSectionHeading('EXPERIENCE & HIGHLIGHTS');
    for (const line of sec.experience) {
      children.push(
        new Paragraph({
          bullet: { level: 0 },
          spacing: { after: 50 },
          children: [
            new TextRun({
              text: String(line),
              size: 20,
              font: 'Calibri',
            }),
          ],
        })
      );
    }
  }

  if (Array.isArray(sec.projects) && sec.projects.length > 0) {
    addSectionHeading('PROJECTS');
    for (const line of sec.projects) {
      children.push(
        new Paragraph({
          bullet: { level: 0 },
          spacing: { after: 50 },
          children: [
            new TextRun({
              text: String(line),
              size: 20,
              font: 'Calibri',
            }),
          ],
        })
      );
    }
  }

  if (Array.isArray(sec.education) && sec.education.length > 0) {
    addSectionHeading('EDUCATION');
    for (const line of sec.education) {
      children.push(
        new Paragraph({
          spacing: { after: 40 },
          children: [
            new TextRun({
              text: String(line),
              size: 20,
              font: 'Calibri',
            }),
          ],
        })
      );
    }
  }

  if (Array.isArray(sec.certifications) && sec.certifications.length > 0) {
    addSectionHeading('CERTIFICATIONS');
    for (const line of sec.certifications) {
      children.push(
        new Paragraph({
          bullet: { level: 0 },
          spacing: { after: 40 },
          children: [
            new TextRun({
              text: String(line),
              size: 20,
              font: 'Calibri',
            }),
          ],
        })
      );
    }
  }

  const doc = new Document({
    sections: [
      {
        properties: {
          page: {
            margin: { top: 720, right: 720, bottom: 720, left: 720 },
          },
        },
        children,
      },
    ],
  });

  return Packer.toBuffer(doc);
}

function sanitizePdfText(value) {
  return String(value ?? '')
    .replace(/[\u2018\u2019]/g, "'")
    .replace(/[\u201C\u201D]/g, '"')
    .replace(/[\u2013\u2014]/g, '-')
    .replace(/\u2022/g, '|')
    .replace(/\u00A0/g, ' ')
    .replace(/[^\x09\x0A\x0D\x20-\x7E\xA1-\xFF]/g, ' ')
    .replace(/[ \t]+/g, ' ')
    .trim();
}

export function generateAtsPdfBuffer(resumeVersion) {
  return new Promise((resolve, reject) => {
    try {
      const doc = new PDFDocument({
        size: 'A4',
        margin: 46,
        info: {
          Title: sanitizePdfText(resumeVersion?.name || 'ATS Updated Resume'),
          Author: sanitizePdfText(resumeVersion?.sections?.fullName || 'Candidate'),
          Subject: sanitizePdfText(resumeVersion?.targetRole || resumeVersion?.domainName || 'Resume'),
        },
      });

      const chunks = [];
      doc.on('data', (chunk) => chunks.push(chunk));
      doc.on('end', () => resolve(Buffer.concat(chunks)));
      doc.on('error', reject);

      const sec = resumeVersion?.sections || {};
      const pageWidth = doc.page.width - doc.page.margins.left - doc.page.margins.right;
      const leftX = doc.page.margins.left;
      const bottomLimit = () => doc.page.height - doc.page.margins.bottom;

      function ensureSpace(minPoints) {
        if (doc.y + minPoints > bottomLimit()) {
          doc.addPage();
        }
      }

      // Header: Candidate name, target role/domain, contact line
      const fullName = sanitizePdfText(sec.fullName || 'Candidate');
      doc.font('Helvetica-Bold').fontSize(18).fillColor('#1E1B19')
        .text(fullName, leftX, doc.y, { width: pageWidth, align: 'center' });
      doc.moveDown(0.2);

      if (resumeVersion?.targetRole || resumeVersion?.domainName) {
        const subLine = sanitizePdfText(
          [resumeVersion.targetRole, resumeVersion.domainName].filter(Boolean).join('  |  ')
        );
        doc.font('Helvetica-Bold').fontSize(10).fillColor('#9B2F00')
          .text(subLine, leftX, doc.y, { width: pageWidth, align: 'center' });
        doc.moveDown(0.18);
      }

      if (sec.contactLine) {
        doc.font('Helvetica').fontSize(9).fillColor('#59413A')
          .text(sanitizePdfText(sec.contactLine), leftX, doc.y, { width: pageWidth, align: 'center' });
      }

      doc.moveDown(0.45);
      doc.moveTo(leftX, doc.y).lineTo(leftX + pageWidth, doc.y).lineWidth(1).strokeColor('#E2D9D5').stroke();
      doc.moveDown(0.45);

      function addSectionHeading(title) {
        ensureSpace(46);
        doc.moveDown(0.35);
        doc.font('Helvetica-Bold').fontSize(10.5).fillColor('#1E1B19')
          .text(sanitizePdfText(title), leftX, doc.y, { width: pageWidth });
        const lineY = doc.y + 2;
        doc.moveTo(leftX, lineY).lineTo(leftX + pageWidth, lineY).lineWidth(1.1).strokeColor('#9B2F00').stroke();
        doc.y = lineY + 6;
      }

      function addBulletLine(text) {
        const clean = sanitizePdfText(text);
        if (!clean) return;
        ensureSpace(22);
        const startY = doc.y;
        doc.font('Helvetica-Bold').fontSize(9.5).fillColor('#9B2F00')
          .text('-', leftX + 2, startY, { width: 10, continued: false });
        doc.font('Helvetica').fontSize(9.5).fillColor('#1E1B19')
          .text(clean, leftX + 12, startY, { width: pageWidth - 12, lineGap: 2 });
        doc.moveDown(0.2);
      }

      const hasStructuredSections = Boolean(
        sec.summary ||
        (Array.isArray(sec.skills) && sec.skills.length > 0) ||
        (Array.isArray(sec.experience) && sec.experience.length > 0) ||
        (Array.isArray(sec.projects) && sec.projects.length > 0) ||
        (Array.isArray(sec.education) && sec.education.length > 0) ||
        (Array.isArray(sec.certifications) && sec.certifications.length > 0)
      );

      if (hasStructuredSections) {
        if (sec.summary) {
          addSectionHeading('PROFESSIONAL SUMMARY');
          doc.font('Helvetica').fontSize(9.5).fillColor('#1E1B19')
            .text(sanitizePdfText(sec.summary), leftX, doc.y, { width: pageWidth, lineGap: 2.5 });
          doc.moveDown(0.25);
        }

        if (Array.isArray(sec.skills) && sec.skills.length > 0) {
          addSectionHeading('TECHNICAL & CORE SKILLS');
          const skillsLine = sec.skills.map((s) => sanitizePdfText(s)).filter(Boolean).join('   |   ');
          doc.font('Helvetica').fontSize(9.5).fillColor('#1E1B19')
            .text(skillsLine, leftX, doc.y, { width: pageWidth, lineGap: 2.5 });
          doc.moveDown(0.25);
        }

        if (Array.isArray(sec.experience) && sec.experience.length > 0) {
          addSectionHeading('EXPERIENCE & HIGHLIGHTS');
          for (const line of sec.experience) addBulletLine(line);
        }

        if (Array.isArray(sec.projects) && sec.projects.length > 0) {
          addSectionHeading('PROJECTS');
          for (const line of sec.projects) addBulletLine(line);
        }

        if (Array.isArray(sec.education) && sec.education.length > 0) {
          addSectionHeading('EDUCATION');
          for (const line of sec.education) {
            const clean = sanitizePdfText(line);
            if (!clean) continue;
            ensureSpace(18);
            doc.font('Helvetica').fontSize(9.5).fillColor('#1E1B19')
              .text(clean, leftX, doc.y, { width: pageWidth, lineGap: 2 });
            doc.moveDown(0.18);
          }
        }

        if (Array.isArray(sec.certifications) && sec.certifications.length > 0) {
          addSectionHeading('CERTIFICATIONS');
          for (const line of sec.certifications) addBulletLine(line);
        }
      } else {
        const fallbackLines = String(resumeVersion?.atsText || 'No parsed resume text available.').split(/\r?\n/);
        for (const rawLine of fallbackLines) {
          const clean = sanitizePdfText(rawLine);
          if (!clean) {
            doc.moveDown(0.35);
            continue;
          }
          ensureSpace(16);
          doc.font('Helvetica').fontSize(9.5).fillColor('#1E1B19')
            .text(clean, leftX, doc.y, { width: pageWidth, lineGap: 2 });
        }
      }

      // Subtle footer with ATS score & domain label
      const scoreMeta = [];
      if (resumeVersion?.domainScore != null) scoreMeta.push(`Domain Score: ${resumeVersion.domainScore}/100`);
      if (resumeVersion?.atsScore != null) scoreMeta.push(`ATS: ${resumeVersion.atsScore}/100`);
      if (resumeVersion?.jdMatchScore != null) scoreMeta.push(`JD Match: ${resumeVersion.jdMatchScore}%`);
      if (scoreMeta.length > 0) {
        ensureSpace(26);
        doc.moveDown(0.7);
        doc.moveTo(leftX, doc.y).lineTo(leftX + pageWidth, doc.y).lineWidth(0.5).strokeColor('#E2D9D5').stroke();
        doc.moveDown(0.25);
        doc.font('Helvetica').fontSize(7.5).fillColor('#7A6660')
          .text(`AI JobApply ATS-Formatted PDF  |  ${scoreMeta.join('  |  ')}`, leftX, doc.y, { width: pageWidth, align: 'center' });
      }

      doc.end();
    } catch (err) {
      reject(err);
    }
  });
}
