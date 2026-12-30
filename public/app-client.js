(function () {
  if (window.__AI_JOBAPPLY_CLIENT_LOADED__) return;
  window.__AI_JOBAPPLY_CLIENT_LOADED__ = true;

  let appState = null;
  let activePortalModalSlug = null;
  let activeApplyModalPortal = null;

  const PATH = window.location.pathname.replace(/\/+$/, '') || '/dashboard';

  function esc(val) {
    return String(val ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&#39;');
  }

  function showToast(msg, duration = 3500) {
    const toast = document.getElementById('action-toast');
    const toastText = document.getElementById('action-toast-text');
    if (toast && toastText) {
      toastText.textContent = msg;
      toast.hidden = false;
      clearTimeout(window.__jobapplyToastTimer);
      window.__jobapplyToastTimer = setTimeout(function () {
        toast.hidden = true;
      }, duration);
    }
  }

  async function api(url, options = {}) {
    const resp = await fetch(url, {
      headers: { 'Content-Type': 'application/json', ...(options.headers || {}) },
      ...options,
    });
    const data = await resp.json().catch(function () { return {}; });
    if (!resp.ok) {
      const err = new Error(data.error || `Request failed (${resp.status})`);
      err.code = data.code;
      err.status = resp.status;
      throw err;
    }
    return data;
  }

  async function fetchState() {
    appState = await api('/api/state', { method: 'GET' });
    renderGlobalChrome();
    renderCurrentPage();
    return appState;
  }

  function getPortalByNameOrSlug(val) {
    if (!appState || !appState.portals) return null;
    const key = String(val || '').toLowerCase();
    return appState.portals.find(function (p) {
      return p.slug === key || p.name.toLowerCase() === key;
    }) || null;
  }

  function statusBadgeClass(status) {
    if (status === 'Submitted' || status === 'Confirmation Verified' || status === 'Interview Scheduled' || status === 'Offer Received') {
      return 'bg-light-success-container dark:bg-dark-success-container text-light-on-success-container dark:text-dark-on-success-container';
    }
    if (status === 'Matched' || status === 'Ready to Apply' || status === 'Applied' || status === 'Shortlisted' || status === 'Already Applied') {
      return 'bg-light-surface-variant dark:bg-dark-surface-variant text-light-primary dark:text-dark-primary';
    }
    if (status === 'Awaiting Manual Action' || status === 'Awaiting Approval' || status === 'Manual Action Required' || status === 'Prepared' || status === 'Pending' || status === 'Under Review' || status === 'Discovered') {
      return 'bg-light-warning-container dark:bg-dark-warning-container text-light-on-warning-container dark:text-dark-on-warning-container';
    }
    if (status === 'Withdrawn') {
      return 'bg-light-surface-container dark:bg-dark-surface-container text-light-on-surface-variant dark:text-dark-on-surface-variant';
    }
    return 'bg-light-error-container dark:bg-dark-error-container text-light-on-error-container dark:text-dark-on-error-container';
  }

  function safeExternalUrl(raw) {
    const s = String(raw || '').trim();
    return /^https?:\/\//i.test(s) ? s : '';
  }

  const WORKFLOW_STATUS_OPTIONS = [
    'Discovered',
    'Matched',
    'Ready to Apply',
    'Awaiting Manual Action',
    'Submitted',
    'Failed',
    'Already Applied',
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

  function sourceBadgeClass(status) {
    if (status === 'Connected' || status === 'Authenticated') {
      return 'bg-light-success-container dark:bg-dark-success-container text-light-on-success-container dark:text-dark-on-success-container';
    }
    if (status === 'Configuration Saved' || status === 'Authentication Pending') {
      return 'bg-light-surface-variant dark:bg-dark-surface-variant text-light-primary dark:text-dark-primary';
    }
    if (status === 'Authentication required' || status === 'Integration unavailable' || status === 'Session Expired') {
      return 'bg-light-warning-container dark:bg-dark-warning-container text-light-on-warning-container dark:text-dark-on-warning-container';
    }
    if (status === 'Error' || status === 'Authentication Failed') {
      return 'bg-light-error-container dark:bg-dark-error-container text-light-on-error-container dark:text-dark-on-error-container';
    }
    return 'bg-light-surface-container dark:bg-dark-surface-container text-light-on-surface-variant dark:text-dark-on-surface-variant';
  }

  function getIncludeSummaryFlag() {
    const labels = document.querySelectorAll('section[aria-label="Excel workbook configuration"] label');
    for (const lbl of labels) {
      if (lbl.textContent && lbl.textContent.includes('Include Dashboard Summary sheet')) {
        const cb = lbl.querySelector('input[type="checkbox"]');
        return cb ? cb.checked : true;
      }
    }
    return true;
  }

  async function downloadExcelReport() {
    const includeSummary = getIncludeSummaryFlag();
    const count = appState?.applications?.length || 0;
    try {
      const resp = await fetch(`/api/reports/export?format=xlsx&includeSummary=${includeSummary ? '1' : '0'}`, {
        cache: 'no-store',
      });
      if (!resp.ok) {
        const err = await resp.json().catch(function () { return {}; });
        throw new Error(err.error || `Excel download failed (${resp.status})`);
      }
      const rawBuf = await resp.arrayBuffer();
      const blob = new Blob([rawBuf], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      const blobUrl = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = blobUrl;
      a.download = 'AI_JobApply_Tracker.xlsx';
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(function () { URL.revokeObjectURL(blobUrl); }, 2500);
      const sheetCnt = includeSummary ? 3 : 2;
      showToast(`Downloaded AI_JobApply_Tracker.xlsx (${count} app row${count === 1 ? '' : 's'}, ${sheetCnt} sheets).`);
      setTimeout(function () { fetchState().catch(function () {}); }, 600);
    } catch (err) {
      showToast(err.message || 'Could not download Excel workbook.');
    }
  }

  async function downloadCsvReport() {
    const count = appState?.applications?.length || 0;
    try {
      const resp = await fetch('/api/reports/export?format=csv', { cache: 'no-store' });
      if (!resp.ok) throw new Error(`CSV download failed (${resp.status})`);
      const blob = new Blob([await resp.arrayBuffer()], { type: 'text/csv;charset=utf-8' });
      const blobUrl = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = blobUrl;
      a.download = 'AI_JobApply_Tracker.csv';
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(function () { URL.revokeObjectURL(blobUrl); }, 2500);
      showToast(`Downloaded AI_JobApply_Tracker.csv (${count} row${count === 1 ? '' : 's'}).`);
    } catch (err) {
      showToast(err.message || 'Could not download CSV report.');
    }
  }

  let excelViewerState = {
    activeSheet: 'applications',
    search: '',
    status: '',
    showFullUrls: false,
    previewData: null,
  };

  // --- Shared Modals (Portal Connect + Apply Now Extra Jobs) ---

  function ensureModals() {
    if (!document.getElementById('ja-portal-modal')) {
      const portalModal = document.createElement('div');
      portalModal.id = 'ja-portal-modal';
      portalModal.hidden = true;
      portalModal.setAttribute('role', 'dialog');
      portalModal.setAttribute('aria-modal', 'true');
      portalModal.className = 'fixed inset-0 z-50 flex items-center justify-center p-gutter-lg bg-light-on-surface/50 dark:bg-dark-surface-container-lowest/80';
      portalModal.innerHTML = [
        '<div class="w-full max-w-lg bg-light-surface-container-lowest dark:bg-dark-surface-container-low border border-light-outline-variant dark:border-dark-outline-variant rounded-md p-gutter-lg flex flex-col gap-gutter-md">',
        '  <header class="flex items-start justify-between gap-gutter-sm">',
        '    <div class="flex items-center gap-gutter-sm">',
        '      <span class="inline-flex items-center justify-center w-8 h-8 rounded-sm bg-light-surface-variant dark:bg-dark-surface-variant text-light-primary dark:text-dark-primary">',
        '        <span class="material-symbols-outlined text-body-lg" aria-hidden="true">link</span>',
        '      </span>',
        '      <div>',
        '        <h2 id="ja-pm-title" class="font-headline text-headline-sm text-light-on-surface dark:text-dark-on-surface">Connect portal</h2>',
        '        <p id="ja-pm-subtitle" class="font-body text-body-sm text-light-on-surface-variant dark:text-dark-on-surface-variant"></p>',
        '      </div>',
        '    </div>',
        '    <button type="button" id="ja-pm-close" aria-label="Close modal" class="p-gutter-xs rounded-sm text-light-on-surface-variant dark:text-dark-on-surface-variant hover:bg-light-surface-container dark:hover:bg-dark-surface-container">',
        '      <span class="material-symbols-outlined text-body-lg" aria-hidden="true">close</span>',
        '    </button>',
        '  </header>',
        '  <div id="ja-pm-status-banner" hidden class="px-gutter-md py-gutter-sm rounded-sm bg-light-success-container dark:bg-dark-success-container text-light-on-success-container dark:text-dark-on-success-container font-body text-body-sm"></div>',
        '  <div id="ja-pm-error" hidden class="px-gutter-md py-gutter-sm rounded-sm bg-light-error-container dark:bg-dark-error-container text-light-on-error-container dark:text-dark-on-error-container font-body text-body-sm"></div>',
        '  <form id="ja-pm-form" class="flex flex-col gap-gutter-md">',
        '    <label id="ja-pm-email-wrap" class="flex flex-col gap-gutter-xs">',
        '      <span class="font-label text-label-md text-light-on-surface dark:text-dark-on-surface">Account email or username</span>',
        '      <input id="ja-pm-email" type="text" placeholder="you@example.com" class="w-full px-gutter-md py-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant text-light-on-surface dark:text-dark-on-surface font-body text-body-md focus:outline-none focus:ring-2 focus:ring-light-primary">',
        '    </label>',
        '    <label class="flex flex-col gap-gutter-xs">',
        '      <span class="font-label text-label-md text-light-on-surface dark:text-dark-on-surface">Connection method</span>',
        '      <select id="ja-pm-method" class="w-full px-gutter-md py-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant text-light-on-surface dark:text-dark-on-surface font-body text-body-md focus:outline-none focus:ring-2 focus:ring-light-primary">',
        '        <option value="browser_session">Authorized browser session (recommended — no password stored)</option>',
        '        <option value="session_token">Easy Apply / API session token</option>',
        '        <option value="public_api">Official public API feed</option>',
        '        <option value="ats_url">Direct ATS board URL</option>',
        '      </select>',
        '    </label>',
        '    <label id="ja-pm-token-wrap" hidden class="flex flex-col gap-gutter-xs">',
        '      <span class="font-label text-label-md text-light-on-surface dark:text-dark-on-surface">Session token or API key (hashed securely, never shown again)</span>',
        '      <input id="ja-pm-token" type="password" autocomplete="off" placeholder="Optional token..." class="w-full px-gutter-md py-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant text-light-on-surface dark:text-dark-on-surface font-mono text-mono-sm focus:outline-none focus:ring-2 focus:ring-light-primary">',
        '    </label>',
        '    <label class="flex flex-col gap-gutter-xs">',
        '      <span class="font-label text-label-md text-light-on-surface dark:text-dark-on-surface">Portal / profile URL</span>',
        '      <input id="ja-pm-url" type="url" placeholder="https://..." class="w-full px-gutter-md py-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant text-light-on-surface dark:text-dark-on-surface font-mono text-mono-sm focus:outline-none focus:ring-2 focus:ring-light-primary">',
        '    </label>',
        '    <label class="flex items-center gap-gutter-sm cursor-pointer">',
        '      <input id="ja-pm-autoselect" type="checkbox" checked class="rounded-sm border-light-outline dark:border-dark-outline text-light-primary focus:ring-light-primary">',
        '      <span class="font-body text-body-sm text-light-on-surface dark:text-dark-on-surface">Include automatically in daily schedule &amp; Apply Now runs</span>',
        '    </label>',
        '    <div id="ja-pm-naukri-auth" hidden class="p-gutter-md rounded-sm bg-light-surface-container-low dark:bg-dark-surface-container border border-light-outline-variant dark:border-dark-outline-variant flex flex-col gap-gutter-sm">',
        '      <div class="flex flex-wrap items-center justify-between gap-2">',
        '        <span class="font-label text-label-sm text-light-on-surface dark:text-dark-on-surface">Authorized Browser Authentication</span>',
        '        <span id="ja-pm-naukri-state-pill" class="px-2 py-0.5 rounded-sm font-mono text-[11px]">Not Connected</span>',
        '      </div>',
        '      <p id="ja-pm-naukri-meta" class="font-mono text-[11px] text-light-on-surface-variant break-words"></p>',
        '      <div class="flex flex-wrap items-center gap-gutter-xs">',
        '        <button type="button" id="ja-pm-naukri-start" class="h-8 px-gutter-md rounded-sm bg-light-secondary dark:bg-dark-secondary text-white font-label text-label-sm">1. Start Browser Login ↗</button>',
        '        <a href="/api/portals/naukri/helper-script" download="naukri-login-helper.mjs" class="h-8 px-gutter-md inline-flex items-center rounded-sm border border-light-outline-variant dark:border-dark-outline-variant bg-light-surface dark:bg-dark-surface text-light-on-surface dark:text-dark-on-surface font-label text-label-sm">Local Helper (.mjs)</a>',
        '      </div>',
        '      <div class="flex flex-col gap-1 pt-1 border-t border-light-outline-variant dark:border-dark-outline-variant">',
        '        <span class="font-label text-[11px] text-light-on-surface dark:text-dark-on-surface">2. Import Authorized Session Cookies (AES-256-GCM encrypted — NO password ever requested)</span>',
        '        <textarea id="ja-pm-naukri-cookies" rows="2" placeholder="Paste *.naukri.com cookies JSON from Local Helper or browser Cookie header..." class="w-full px-gutter-sm py-gutter-xs rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant font-mono text-[11px]"></textarea>',
        '        <div class="flex items-center gap-gutter-xs">',
        '          <button type="button" id="ja-pm-naukri-import" class="h-8 px-gutter-md rounded-sm bg-light-primary dark:bg-dark-primary text-light-on-primary font-label text-label-sm">Encrypt &amp; Verify Session</button>',
        '          <button type="button" id="ja-pm-naukri-clear-session" class="h-8 px-gutter-sm rounded-sm border border-light-outline-variant font-label text-label-sm">Clear Session</button>',
        '        </div>',
        '      </div>',
        '    </div>',
        '    <div id="ja-pm-steps" hidden class="p-gutter-md rounded-sm bg-light-surface-container-low dark:bg-dark-surface-container border border-light-outline-variant dark:border-dark-outline-variant flex flex-col gap-gutter-xs max-h-40 overflow-y-auto"></div>',
        '    <p class="font-body text-body-sm text-light-on-surface-variant dark:text-dark-on-surface-variant">Security note: AI JobApply never asks for or stores your portal password in plaintext, and never bypasses OTP or CAPTCHA.</p>',
        '    <div class="flex flex-wrap items-center justify-between gap-gutter-sm pt-gutter-xs border-t border-light-outline-variant dark:border-dark-outline-variant">',
        '      <div class="flex items-center gap-gutter-sm">',
        '        <button type="button" id="ja-pm-disconnect" hidden class="h-9 px-gutter-md rounded-sm border border-light-error dark:border-dark-error text-light-error dark:text-dark-error font-label text-label-md hover:bg-light-error-container dark:hover:bg-dark-error-container">Disconnect</button>',
        '        <button type="button" id="ja-pm-verify" hidden class="h-9 px-gutter-md rounded-sm border border-light-outline-variant dark:border-dark-outline-variant text-light-on-surface dark:text-dark-on-surface font-label text-label-md hover:bg-light-surface-container dark:hover:bg-dark-surface-container">Re-verify</button>',
        '      </div>',
        '      <div class="flex items-center gap-gutter-sm ml-auto">',
        '        <button type="button" id="ja-pm-cancel" class="h-9 px-gutter-md rounded-sm border border-light-outline-variant dark:border-dark-outline-variant bg-light-surface dark:bg-dark-surface text-light-on-surface dark:text-dark-on-surface font-label text-label-md hover:bg-light-surface-container dark:hover:bg-dark-surface-container">Cancel</button>',
        '        <button type="submit" id="ja-pm-submit" class="h-9 px-gutter-lg rounded-sm bg-light-primary dark:bg-dark-primary text-light-on-primary dark:text-dark-on-primary hover:bg-light-primary-container dark:hover:bg-dark-primary-container font-label text-label-md">Save Config</button>',
        '      </div>',
        '    </div>',
        '  </form>',
        '</div>',
      ].join('\n');
      document.body.appendChild(portalModal);

      const closePortalModal = function () { portalModal.hidden = true; };
      portalModal.querySelector('#ja-pm-close').addEventListener('click', closePortalModal);
      portalModal.querySelector('#ja-pm-cancel').addEventListener('click', closePortalModal);
      portalModal.addEventListener('click', function (e) {
        if (e.target === portalModal) closePortalModal();
      });
      portalModal.querySelector('#ja-pm-method').addEventListener('change', function (e) {
        portalModal.querySelector('#ja-pm-token-wrap').hidden = e.target.value !== 'session_token';
      });
      portalModal.querySelector('#ja-pm-form').addEventListener('submit', submitPortalConnect);
      portalModal.querySelector('#ja-pm-disconnect').addEventListener('click', submitPortalDisconnect);
      portalModal.querySelector('#ja-pm-verify').addEventListener('click', submitPortalVerify);
      portalModal.querySelector('#ja-pm-naukri-start').addEventListener('click', startNaukriAuthFlow);
      portalModal.querySelector('#ja-pm-naukri-import').addEventListener('click', importNaukriSession);
      portalModal.querySelector('#ja-pm-naukri-clear-session').addEventListener('click', clearNaukriSessionOnly);
    }

    if (!document.getElementById('ja-apply-modal')) {
      const applyModal = document.createElement('div');
      applyModal.id = 'ja-apply-modal';
      applyModal.hidden = true;
      applyModal.setAttribute('role', 'dialog');
      applyModal.setAttribute('aria-modal', 'true');
      applyModal.className = 'fixed inset-0 z-50 flex items-center justify-center p-gutter-lg bg-light-on-surface/50 dark:bg-dark-surface-container-lowest/80';
      applyModal.innerHTML = [
        '<div class="w-full max-w-lg bg-light-surface-container-lowest dark:bg-dark-surface-container-low border border-light-outline-variant dark:border-dark-outline-variant rounded-md p-gutter-lg flex flex-col gap-gutter-md">',
        '  <header class="flex items-start justify-between gap-gutter-sm">',
        '    <div class="flex items-center gap-gutter-sm">',
        '      <span class="inline-flex items-center justify-center w-8 h-8 rounded-sm bg-light-primary dark:bg-dark-primary text-light-on-primary dark:text-dark-on-primary">',
        '        <span class="material-symbols-outlined text-body-lg" aria-hidden="true">bolt</span>',
        '      </span>',
        '      <div>',
        '        <h2 class="font-headline text-headline-sm text-light-on-surface dark:text-dark-on-surface">Prepare Real Applications</h2>',
        '        <p class="font-body text-body-sm text-light-on-surface-variant dark:text-dark-on-surface-variant">Matches real live jobs, checks each URL, builds cover letters &amp; autofill packets for your approval</p>',
        '      </div>',
        '    </div>',
        '    <button type="button" id="ja-am-close" aria-label="Close modal" class="p-gutter-xs rounded-sm text-light-on-surface-variant dark:text-dark-on-surface-variant hover:bg-light-surface-container dark:hover:bg-dark-surface-container">',
        '      <span class="material-symbols-outlined text-body-lg" aria-hidden="true">close</span>',
        '    </button>',
        '  </header>',
        '  <div id="ja-am-no-portals" hidden class="p-gutter-md rounded-sm bg-light-warning-container dark:bg-dark-warning-container text-light-on-warning-container dark:text-dark-on-warning-container flex flex-col gap-gutter-sm">',
        '    <p class="font-body text-body-sm">No live jobs have been discovered yet. Run a Live Job Discovery scan first to fetch real listings from Greenhouse, Lever, Ashby, Remote OK, Himalayas, Arbeitnow, and Jobicy.</p>',
        '    <div><a href="/job-discovery" class="inline-flex items-center gap-gutter-xs h-8 px-gutter-md rounded-sm bg-light-primary dark:bg-dark-primary text-light-on-primary dark:text-dark-on-primary font-label text-label-sm">Go to Job Discovery</a></div>',
        '  </div>',
        '  <div id="ja-am-error" hidden class="px-gutter-md py-gutter-sm rounded-sm bg-light-error-container dark:bg-dark-error-container text-light-on-error-container dark:text-dark-on-error-container font-body text-body-sm"></div>',
        '  <div id="ja-am-result" hidden class="p-gutter-md rounded-sm bg-light-success-container dark:bg-dark-success-container text-light-on-success-container dark:text-dark-on-success-container flex flex-col gap-gutter-xs"></div>',
        '  <form id="ja-am-form" class="flex flex-col gap-gutter-md">',
        '    <div class="flex flex-col gap-gutter-xs">',
        '      <span class="font-label text-label-md text-light-on-surface dark:text-dark-on-surface">Extra jobs to apply to right now</span>',
        '      <div class="flex flex-wrap items-center gap-gutter-xs">',
        '        <button type="button" data-extra-count="1" class="ja-count-pill h-8 px-gutter-md rounded-sm border border-light-outline-variant dark:border-dark-outline-variant bg-light-surface dark:bg-dark-surface text-light-on-surface dark:text-dark-on-surface font-mono text-mono-sm">1</button>',
        '        <button type="button" data-extra-count="3" class="ja-count-pill h-8 px-gutter-md rounded-sm border border-light-outline-variant dark:border-dark-outline-variant bg-light-surface dark:bg-dark-surface text-light-on-surface dark:text-dark-on-surface font-mono text-mono-sm">3</button>',
        '        <button type="button" data-extra-count="5" class="ja-count-pill h-8 px-gutter-md rounded-sm border border-light-primary dark:border-dark-primary bg-light-surface-variant dark:bg-dark-surface-variant text-light-primary dark:text-dark-primary font-mono text-mono-sm">5</button>',
        '        <button type="button" data-extra-count="10" class="ja-count-pill h-8 px-gutter-md rounded-sm border border-light-outline-variant dark:border-dark-outline-variant bg-light-surface dark:bg-dark-surface text-light-on-surface dark:text-dark-on-surface font-mono text-mono-sm">10</button>',
        '        <button type="button" data-extra-count="15" class="ja-count-pill h-8 px-gutter-md rounded-sm border border-light-outline-variant dark:border-dark-outline-variant bg-light-surface dark:bg-dark-surface text-light-on-surface dark:text-dark-on-surface font-mono text-mono-sm">15</button>',
        '        <input id="ja-am-count" type="number" min="1" max="25" value="5" class="w-20 h-8 px-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant text-light-on-surface dark:text-dark-on-surface font-mono text-mono-sm tabular-nums">',
        '      </div>',
        '    </div>',
        '    <label class="flex flex-col gap-gutter-xs">',
        '      <span class="font-label text-label-md text-light-on-surface dark:text-dark-on-surface">Target domain for JD similarity matching</span>',
        '      <select id="ja-am-domain" class="h-9 px-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant text-light-on-surface dark:text-dark-on-surface font-body text-body-sm"></select>',
        '      <p id="ja-am-resume-note" class="font-mono text-mono-sm text-light-on-surface-variant dark:text-dark-on-surface-variant"></p>',
        '    </label>',
        '    <div class="flex flex-col gap-gutter-xs">',
        '      <span class="font-label text-label-md text-light-on-surface dark:text-dark-on-surface">Filter by source portal (optional)</span>',
        '      <div id="ja-am-portals" class="grid grid-cols-2 gap-gutter-xs"></div>',
        '    </div>',
        '    <label class="flex flex-col gap-gutter-xs">',
        '      <div class="flex items-center justify-between">',
        '        <span class="font-label text-label-md text-light-on-surface dark:text-dark-on-surface">Minimum relevance score</span>',
        '        <span id="ja-am-score-val" class="font-mono text-mono-sm text-light-secondary dark:text-dark-secondary tabular-nums">50</span>',
        '      </div>',
        '      <input id="ja-am-score" type="range" min="0" max="95" value="50" class="w-full accent-light-primary dark:accent-dark-primary">',
        '    </label>',
        '    <div class="flex flex-col gap-gutter-xs p-gutter-sm rounded-sm bg-light-surface-container-low dark:bg-dark-surface-container border border-light-outline-variant dark:border-dark-outline-variant">',
        '      <p class="font-body text-body-sm text-light-on-surface-variant dark:text-dark-on-surface-variant">Applications are prepared as <strong>Awaiting Approval</strong> and never marked Submitted until you open the employer form, submit, and record your confirmation reference.</p>',
        '      <input id="ja-am-exceed" type="checkbox" checked hidden>',
        '      <input id="ja-am-approval" type="checkbox" checked hidden>',
        '    </div>',
        '    <div id="ja-am-schedule-note" class="font-mono text-mono-sm text-light-on-surface-variant dark:text-dark-on-surface-variant tabular-nums"></div>',
        '    <div class="flex flex-wrap items-center justify-between gap-gutter-sm pt-gutter-xs border-t border-light-outline-variant dark:border-dark-outline-variant">',
        '      <a href="/application-tracker" class="font-label text-label-sm text-light-secondary dark:text-dark-secondary hover:underline">View Tracker</a>',
        '      <div class="flex items-center gap-gutter-sm">',
        '        <button type="button" id="ja-am-cancel" class="h-9 px-gutter-md rounded-sm border border-light-outline-variant dark:border-dark-outline-variant bg-light-surface dark:bg-dark-surface text-light-on-surface dark:text-dark-on-surface font-label text-label-md hover:bg-light-surface-container dark:hover:bg-dark-surface-container">Close</button>',
        '        <button type="submit" id="ja-am-submit" class="h-9 px-gutter-lg rounded-sm bg-light-primary dark:bg-dark-primary text-light-on-primary dark:text-dark-on-primary hover:bg-light-primary-container dark:hover:bg-dark-primary-container font-label text-label-md">Apply Now</button>',
        '      </div>',
        '    </div>',
        '  </form>',
        '</div>',
      ].join('\n');
      document.body.appendChild(applyModal);

      const closeApplyModal = function () { applyModal.hidden = true; };
      applyModal.querySelector('#ja-am-close').addEventListener('click', closeApplyModal);
      applyModal.querySelector('#ja-am-cancel').addEventListener('click', closeApplyModal);
      applyModal.addEventListener('click', function (e) {
        if (e.target === applyModal) closeApplyModal();
      });
      applyModal.querySelector('#ja-am-score').addEventListener('input', function (e) {
        applyModal.querySelector('#ja-am-score-val').textContent = e.target.value;
      });
      applyModal.querySelector('#ja-am-count').addEventListener('input', function (e) {
        updateApplyModalButtonLabel(e.target.value);
      });
      applyModal.querySelectorAll('.ja-count-pill').forEach(function (pill) {
        pill.addEventListener('click', function () {
          const val = pill.getAttribute('data-extra-count');
          applyModal.querySelector('#ja-am-count').value = val;
          applyModal.querySelectorAll('.ja-count-pill').forEach(function (p) {
            const active = p === pill;
            p.classList.toggle('border-light-primary', active);
            p.classList.toggle('dark:border-dark-primary', active);
            p.classList.toggle('bg-light-surface-variant', active);
            p.classList.toggle('dark:bg-dark-surface-variant', active);
            p.classList.toggle('text-light-primary', active);
            p.classList.toggle('dark:text-dark-primary', active);
            p.classList.toggle('border-light-outline-variant', !active);
            p.classList.toggle('dark:border-dark-outline-variant', !active);
            p.classList.toggle('bg-light-surface', !active);
            p.classList.toggle('dark:bg-dark-surface', !active);
            p.classList.toggle('text-light-on-surface', !active);
            p.classList.toggle('dark:text-dark-on-surface', !active);
          });
          updateApplyModalButtonLabel(val);
        });
      });
      applyModal.querySelector('#ja-am-form').addEventListener('submit', submitApplyNow);
      applyModal.querySelector('#ja-am-domain').addEventListener('change', updateApplyModalResumeNote);
    }

    if (!document.getElementById('ja-resume-preview-modal')) {
      const rpModal = document.createElement('div');
      rpModal.id = 'ja-resume-preview-modal';
      rpModal.hidden = true;
      rpModal.setAttribute('role', 'dialog');
      rpModal.setAttribute('aria-modal', 'true');
      rpModal.className = 'fixed inset-0 z-50 flex items-center justify-center p-gutter-lg bg-light-on-surface/50 dark:bg-dark-surface-container-lowest/80';
      rpModal.innerHTML = [
        '<div class="w-full max-w-3xl max-h-[90vh] flex flex-col bg-light-surface-container-lowest dark:bg-dark-surface-container-low border border-light-outline-variant dark:border-dark-outline-variant rounded-md overflow-hidden">',
        '  <header class="flex items-start justify-between gap-gutter-sm px-gutter-lg py-gutter-md border-b border-light-outline-variant dark:border-dark-outline-variant">',
        '    <div class="min-w-0">',
        '      <h2 id="ja-rp-title" class="font-headline text-headline-sm text-light-on-surface dark:text-dark-on-surface truncate">ATS Resume Preview</h2>',
        '      <p id="ja-rp-subtitle" class="font-body text-body-sm text-light-on-surface-variant dark:text-dark-on-surface-variant"></p>',
        '    </div>',
        '    <button type="button" id="ja-rp-close" aria-label="Close modal" class="p-gutter-xs rounded-sm text-light-on-surface-variant dark:text-dark-on-surface-variant hover:bg-light-surface-container dark:hover:bg-dark-surface-container">',
        '      <span class="material-symbols-outlined text-body-lg" aria-hidden="true">close</span>',
        '    </button>',
        '  </header>',
        '  <div id="ja-rp-body" class="flex-1 overflow-y-auto p-gutter-lg flex flex-col gap-gutter-md"></div>',
        '  <footer class="flex flex-wrap items-center justify-between gap-gutter-sm px-gutter-lg py-gutter-md border-t border-light-outline-variant dark:border-dark-outline-variant bg-light-surface-container-low dark:bg-dark-surface-container">',
        '    <div class="flex flex-wrap items-center gap-gutter-sm">',
        '      <button type="button" id="ja-rp-view-pdf" class="inline-flex items-center gap-gutter-xs h-9 px-gutter-md rounded-sm bg-light-primary dark:bg-dark-primary text-light-on-primary dark:text-dark-on-primary font-label text-label-sm hover:opacity-90">View PDF</button>',
        '      <a id="ja-rp-dl-pdf" href="#" class="inline-flex items-center gap-gutter-xs h-9 px-gutter-md rounded-sm border border-light-primary dark:border-dark-primary bg-light-surface-variant dark:bg-dark-surface-variant text-light-primary dark:text-dark-primary font-label text-label-sm hover:opacity-90">Download PDF</a>',
        '      <a id="ja-rp-dl-docx" href="#" class="inline-flex items-center gap-gutter-xs h-9 px-gutter-md rounded-sm border border-light-outline-variant dark:border-dark-outline-variant bg-light-surface dark:bg-dark-surface text-light-on-surface dark:text-dark-on-surface font-label text-label-sm hover:bg-light-surface-container">DOCX</a>',
        '      <a id="ja-rp-dl-txt" href="#" class="inline-flex items-center gap-gutter-xs h-9 px-gutter-md rounded-sm border border-light-outline-variant dark:border-dark-outline-variant bg-light-surface dark:bg-dark-surface text-light-on-surface dark:text-dark-on-surface font-label text-label-sm hover:bg-light-surface-container">TXT</a>',
        '    </div>',
        '    <div class="flex flex-wrap items-center gap-gutter-sm">',
        '      <button type="button" id="ja-rp-approve" class="h-9 px-gutter-md rounded-sm bg-light-success dark:bg-dark-success text-light-on-success dark:text-dark-on-success font-label text-label-sm">Approve &amp; Use</button>',
        '      <button type="button" id="ja-rp-apply-domain" class="inline-flex items-center gap-gutter-xs h-9 px-gutter-md rounded-sm bg-light-primary dark:bg-dark-primary text-light-on-primary dark:text-dark-on-primary font-label text-label-sm">Apply Matching JDs</button>',
        '    </div>',
        '  </footer>',
        '</div>',
      ].join('\n');
      document.body.appendChild(rpModal);
      const closeRp = function () { rpModal.hidden = true; };
      rpModal.querySelector('#ja-rp-close').addEventListener('click', closeRp);
      rpModal.addEventListener('click', function (e) { if (e.target === rpModal) closeRp(); });
    }

    if (!document.getElementById('ja-pdf-modal')) {
      const pdfModal = document.createElement('div');
      pdfModal.id = 'ja-pdf-modal';
      pdfModal.hidden = true;
      pdfModal.setAttribute('role', 'dialog');
      pdfModal.setAttribute('aria-modal', 'true');
      pdfModal.className = 'fixed inset-0 z-50 flex items-center justify-center p-gutter-md bg-light-on-surface/60 dark:bg-dark-surface-container-lowest/85';
      pdfModal.innerHTML = [
        '<div class="w-full max-w-5xl h-[92vh] flex flex-col bg-light-surface-container-lowest dark:bg-dark-surface-container-low border border-light-outline-variant dark:border-dark-outline-variant rounded-md overflow-hidden">',
        '  <header class="flex items-center justify-between gap-gutter-sm px-gutter-lg py-gutter-sm border-b border-light-outline-variant dark:border-dark-outline-variant shrink-0">',
        '    <div class="min-w-0">',
        '      <h2 id="ja-pdf-title" class="font-headline text-headline-sm text-light-on-surface dark:text-dark-on-surface truncate">PDF Resume Preview</h2>',
        '      <p id="ja-pdf-subtitle" class="font-body text-body-sm text-light-on-surface-variant dark:text-dark-on-surface-variant truncate"></p>',
        '    </div>',
        '    <div class="flex items-center gap-gutter-sm shrink-0">',
        '      <a id="ja-pdf-dl-link" href="#" class="inline-flex items-center gap-gutter-xs h-8 px-gutter-md rounded-sm bg-light-primary dark:bg-dark-primary text-light-on-primary dark:text-dark-on-primary font-label text-label-sm hover:opacity-90">Download PDF</a>',
        '      <button type="button" id="ja-pdf-close" aria-label="Close PDF preview" class="p-gutter-xs rounded-sm text-light-on-surface-variant dark:text-dark-on-surface-variant hover:bg-light-surface-container dark:hover:bg-dark-surface-container">',
        '        <span class="material-symbols-outlined text-body-lg" aria-hidden="true">close</span>',
        '      </button>',
        '    </div>',
        '  </header>',
        '  <div class="flex-1 bg-light-surface-container dark:bg-dark-surface-container overflow-hidden">',
        '    <iframe id="ja-pdf-frame" title="Updated resume PDF preview" class="w-full h-full border-0" src="about:blank"></iframe>',
        '  </div>',
        '</div>',
      ].join('\n');
      document.body.appendChild(pdfModal);
      const closePdf = function () {
        pdfModal.hidden = true;
        const fr = document.getElementById('ja-pdf-frame');
        if (fr) fr.src = 'about:blank';
      };
      pdfModal.querySelector('#ja-pdf-close').addEventListener('click', closePdf);
      pdfModal.addEventListener('click', function (e) { if (e.target === pdfModal) closePdf(); });
    }

    document.addEventListener('keydown', function (e) {
      if (e.key === 'Escape') {
        const pm = document.getElementById('ja-portal-modal');
        const am = document.getElementById('ja-apply-modal');
        const rp = document.getElementById('ja-resume-preview-modal');
        const pdfm = document.getElementById('ja-pdf-modal');
        if (pm && !pm.hidden) pm.hidden = true;
        if (am && !am.hidden) am.hidden = true;
        if (rp && !rp.hidden) rp.hidden = true;
        if (pdfm && !pdfm.hidden) {
          pdfm.hidden = true;
          const fr = document.getElementById('ja-pdf-frame');
          if (fr) fr.src = 'about:blank';
        }
      }
    });
  }

  function findResumeForDomain(domainSlug) {
    const list = appState?.resumes || [];
    if (!domainSlug) return list.find(function (r) { return r.primary; }) || list[0] || null;
    return list.find(function (r) { return (r.kind === 'updated' || r.kind === 'tailored') && r.domainSlug === domainSlug && r.approvalStatus === 'Approved'; })
      || list.find(function (r) { return (r.kind === 'updated' || r.kind === 'tailored') && r.domainSlug === domainSlug; })
      || list.find(function (r) { return r.primary; })
      || list[0]
      || null;
  }

  function updateApplyModalResumeNote() {
    const sel = document.getElementById('ja-am-domain');
    const note = document.getElementById('ja-am-resume-note');
    if (!sel || !note) return;
    const slug = sel.value;
    const matched = findResumeForDomain(slug);
    if (matched) {
      const scoreInfo = matched.atsScore ? ` · ATS ${matched.atsScore}/100 · JD ${matched.jdMatchScore || 0}%` : '';
      note.textContent = `Resume attached: ${matched.name}${scoreInfo}`;
    } else {
      note.textContent = 'Using default profile resume. Tailor one in Resume Manager for higher JD match.';
    }
  }

  async function copyTextSafe(text, label) {
    try {
      if (navigator.clipboard && navigator.clipboard.writeText) {
        await navigator.clipboard.writeText(text);
      } else {
        throw new Error('fallback');
      }
    } catch {
      const ta = document.createElement('textarea');
      ta.value = text;
      ta.style.position = 'fixed';
      ta.style.opacity = '0';
      document.body.appendChild(ta);
      ta.select();
      try { document.execCommand('copy'); } catch {}
      ta.remove();
    }
    showToast(`Copied ${label || 'text'} to clipboard.`);
  }

  function downloadPlainTextFile(filename, content) {
    const blob = new Blob([content], { type: 'text/plain;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 2000);
    showToast(`Downloaded ${filename}.`);
  }

  const PREP_CHECKLIST_ITEMS = [
    { key: 'research', label: 'Research company product & careers page' },
    { key: 'skills', label: 'Review matched skills & key project stories' },
    { key: 'intro', label: 'Practice 2-minute career pitch' },
    { key: 'jd', label: 'Check JD requirements & likely technical questions' },
    { key: 'thankyou', label: 'Send follow-up / thank-you note after outreach' },
  ];

  let trackerFilterState = {
    search: '',
    status: 'all',
    starredOnly: false,
    dueOnly: false,
  };

  let discoveryFilterState = {
    domain: 'all',
    savedOnly: false,
  };

  let activeDetailKit = { coverLetter: '', coldDm: '', followUpEmail: '' };
  let activeDetailTab = 'coverLetter';

  function todayIsoDate() {
    const d = new Date();
    const y = d.getFullYear();
    const m = String(d.getMonth() + 1).padStart(2, '0');
    const day = String(d.getDate()).padStart(2, '0');
    return `${y}-${m}-${day}`;
  }

  function isFollowUpDue(dateStr) {
    if (!dateStr) return false;
    return String(dateStr) <= todayIsoDate();
  }

  async function openApplicationDetailModal(appId) {
    const app = (appState?.applications || []).find(function (a) { return a.id === appId; });
    if (!app) return;

    let modal = document.getElementById('ja-app-detail-modal');
    if (!modal) {
      modal = document.createElement('div');
      modal.id = 'ja-app-detail-modal';
      modal.setAttribute('role', 'dialog');
      modal.setAttribute('aria-modal', 'true');
      modal.className = 'fixed inset-0 z-50 flex items-center justify-center p-gutter-md bg-light-on-surface/55 dark:bg-dark-surface-container-lowest/85';
      document.body.appendChild(modal);
      modal.addEventListener('click', function (e) { if (e.target === modal) modal.hidden = true; });
    }

    activeDetailTab = 'coverLetter';
    const doneSet = new Set(Array.isArray(app.prepChecklist) ? app.prepChecklist : []);
    const safeUrl = safeExternalUrl(app.url);
    const safeCompanyUrl = safeExternalUrl(app.companyUrl);
    const safeConfirmUrl = safeExternalUrl(app.confirmationUrl);
    const statusOpts = WORKFLOW_STATUS_OPTIONS
      .map(function (st) { return `<option value="${esc(st)}"${app.status === st ? ' selected' : ''}>${esc(st)}</option>`; })
      .join('');

    const checklistHtml = PREP_CHECKLIST_ITEMS.map(function (item) {
      return `<label class="flex items-center gap-gutter-sm px-gutter-sm py-1.5 rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant cursor-pointer"><input type="checkbox" class="ja-ad-prep-cb rounded-sm text-light-primary" value="${esc(item.key)}"${doneSet.has(item.key) ? ' checked' : ''}><span class="font-body text-body-sm text-light-on-surface dark:text-dark-on-surface">${esc(item.label)}</span></label>`;
    }).join('');

    const pkt = app.autofillPacket || {};
    const autofillItems = [
      ['Name', pkt.fullName],
      ['Email', pkt.email],
      ['Phone', pkt.phone],
      ['Location', pkt.location],
      ['Experience', pkt.experience],
      ['LinkedIn / Portfolio', pkt.linkedinUrl || pkt.portfolioUrl],
      ['Resume', pkt.resumeFile || app.resumeUsed],
      ['Skills', Array.isArray(pkt.skills) ? pkt.skills.join(', ') : pkt.skills],
    ].filter(function (pair) { return Boolean(pair[1]); });

    const autofillHtml = autofillItems.length === 0
      ? '<p class="font-body text-body-sm text-light-on-surface-variant">Upload a resume in My Resume to populate your autofill packet.</p>'
      : autofillItems.map(function (pair) {
          return `<div class="flex items-center justify-between gap-2 px-gutter-sm py-1 rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant"><div class="min-w-0"><span class="font-label text-[11px] text-light-on-surface-variant">${esc(pair[0])}:</span> <span class="font-mono text-mono-sm text-light-on-surface dark:text-dark-on-surface break-all">${esc(pair[1])}</span></div><button type="button" data-copy-val="${esc(pair[1])}" class="shrink-0 text-light-secondary font-label text-[11px] hover:underline">Copy</button></div>`;
        }).join('');

    const urlStatusBanner = app.urlCheck
      ? (app.urlCheck.automationBlocked
          ? `<span class="inline-flex items-center gap-1 px-2 py-0.5 rounded-sm bg-light-warning-container text-light-on-warning-container font-mono text-[11px]">Blocked by WAF (HTTP ${esc(app.urlCheck.status || 403)}) — manual open</span>`
          : (app.acceptingApplications === false || app.urlCheck.reachable === false
              ? `<span class="inline-flex items-center gap-1 px-2 py-0.5 rounded-sm bg-light-error-container text-light-on-error-container font-mono text-[11px]">Closed / unreachable: ${esc(app.urlCheck.error || app.urlCheck.status)}</span>`
              : `<span class="inline-flex items-center gap-1 px-2 py-0.5 rounded-sm bg-light-success-container text-light-on-success-container font-mono text-[11px]">Accepting applications (HTTP ${esc(app.urlCheck.status || 200)})</span>`))
      : '';

    const eligibilityBanner = app.eligibility
      ? `<div class="p-gutter-xs px-gutter-sm rounded-sm border border-light-outline-variant dark:border-dark-outline-variant bg-light-surface dark:bg-dark-surface font-body text-[12px]"><strong>Eligibility:</strong> ${esc(app.eligibility.summary || '')}${Array.isArray(app.eligibility.missingSkills) && app.eligibility.missingSkills.length ? ` <span class="text-light-on-surface-variant">(Gaps: ${esc(app.eligibility.missingSkills.join(', '))})</span>` : ''}</div>`
      : '';

    const verificationBanner = (app.status === 'Submitted' || app.status === 'Confirmation Verified')
      ? `<div class="p-gutter-sm rounded-sm bg-light-success-container text-light-on-success-container font-body text-body-sm"><strong>${esc(app.status)}</strong>${app.confirmationRef ? ` · Ref: <span class="font-mono">${esc(app.confirmationRef)}</span>` : ''}${safeConfirmUrl ? ` · <a href="${esc(safeConfirmUrl)}" target="_blank" rel="noopener noreferrer" class="underline">Receipt ↗</a>` : ''}</div>`
      : (app.failureReason ? `<div class="p-gutter-sm rounded-sm bg-light-error-container text-light-on-error-container font-body text-body-sm"><strong>Issue:</strong> ${esc(app.failureReason)}</div>` : '');

    modal.innerHTML = [
      '<div class="w-full max-w-4xl max-h-[92vh] flex flex-col bg-light-surface-container-lowest dark:bg-dark-surface-container-low border border-light-outline-variant dark:border-dark-outline-variant rounded-md overflow-hidden">',
      '  <header class="flex items-start justify-between gap-gutter-sm px-gutter-lg py-gutter-md border-b border-light-outline-variant dark:border-dark-outline-variant">',
      '    <div class="min-w-0">',
      `      <h2 class="font-headline text-headline-sm text-light-on-surface dark:text-dark-on-surface truncate">${esc(app.role)} — ${esc(app.company)}</h2>`,
      `      <div class="flex flex-wrap items-center gap-gutter-sm font-body text-body-sm text-light-on-surface-variant dark:text-dark-on-surface-variant"><span>${esc(app.platform)} · ${esc(app.dateTime || app.date)}</span>${app.score != null ? `<span class="font-mono text-[11px]">Relevance ${esc(app.score)}%</span>` : ''}${urlStatusBanner}${safeUrl ? `<a href="${esc(safeUrl)}" target="_blank" rel="noopener noreferrer" class="text-light-secondary dark:text-dark-secondary font-label text-label-sm hover:underline">Open Real Application ↗</a>` : ''}${safeCompanyUrl ? `<a href="${esc(safeCompanyUrl)}" target="_blank" rel="noopener noreferrer" class="text-light-primary dark:text-dark-primary hover:underline">Careers ↗</a>` : ''}</div>`,
      '    </div>',
      '    <button type="button" id="ja-ad-close" aria-label="Close details" class="w-8 h-8 inline-flex items-center justify-center rounded-sm hover:bg-light-surface-container dark:hover:bg-dark-surface-container"><span class="material-symbols-outlined text-body-lg" aria-hidden="true">close</span></button>',
      '  </header>',
      '  <div class="p-gutter-lg overflow-y-auto grid grid-cols-1 lg:grid-cols-12 gap-gutter-lg">',
      '    <div class="lg:col-span-6 flex flex-col gap-gutter-md">',
      `      ${verificationBanner}`,
      `      ${eligibilityBanner}`,
      '      <div class="p-gutter-sm rounded-sm bg-light-surface-container-low dark:bg-dark-surface-container border border-light-outline-variant dark:border-dark-outline-variant flex flex-col gap-gutter-xs">',
      '        <div class="flex flex-wrap items-center justify-between gap-2">',
      '          <span class="font-label text-label-sm text-light-on-surface dark:text-dark-on-surface">Authorized Submission Workflow</span>',
      `          <span class="inline-flex items-center px-2 py-0.5 rounded-sm font-label text-[11px] ${statusBadgeClass(app.status)}">${esc(app.status)}</span>`,
      '        </div>',
      '        <div class="flex flex-wrap items-center gap-gutter-xs">',
      `          ${(app.status === 'Ready to Apply' || app.status === 'Awaiting Approval' || app.status === 'Prepared' || app.status === 'Pending') ? '<button type="button" id="ja-ad-approve-btn" class="h-8 px-gutter-md rounded-sm bg-light-primary dark:bg-dark-primary text-light-on-primary font-label text-label-sm">Authorize &amp; Open Form</button>' : ''}`,
      `          ${safeUrl ? `<a href="${esc(safeUrl)}" target="_blank" rel="noopener noreferrer" class="h-8 px-gutter-md rounded-sm bg-light-secondary dark:bg-dark-secondary text-white font-label text-label-sm inline-flex items-center">Open Employer Form ↗</a>` : ''}`,
      '        </div>',
      '        <div class="grid grid-cols-1 sm:grid-cols-2 gap-gutter-xs pt-1 border-t border-light-outline-variant dark:border-dark-outline-variant">',
      `          <input id="ja-ad-confirm-ref" type="text" value="${esc(app.confirmationRef || '')}" placeholder="Confirmation ID / email subject" class="h-8 px-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant font-mono text-mono-sm">`,
      `          <input id="ja-ad-confirm-url" type="url" value="${esc(app.confirmationUrl || '')}" placeholder="Receipt URL (https://...)" class="h-8 px-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant font-mono text-mono-sm">`,
      '        </div>',
      '        <div class="flex flex-wrap items-center gap-gutter-xs">',
      '          <button type="button" id="ja-ad-verify-btn" class="h-8 px-gutter-md rounded-sm bg-light-success-container text-light-on-success-container font-label text-label-sm">Verify &amp; Mark Submitted</button>',
      '        </div>',
      '        <div class="flex items-center gap-gutter-xs pt-1 border-t border-light-outline-variant dark:border-dark-outline-variant">',
      '          <input id="ja-ad-fail-reason" type="text" placeholder="Failure reason (e.g. closed role, captcha error)..." class="h-8 flex-1 px-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant font-body text-body-sm">',
      '          <button type="button" id="ja-ad-fail-btn" class="h-8 px-gutter-sm rounded-sm border border-light-error text-light-error font-label text-label-sm whitespace-nowrap">Mark Failed</button>',
      '        </div>',
      '      </div>',
      '      <div class="grid grid-cols-2 gap-gutter-sm">',
      `        <label class="flex flex-col gap-1"><span class="font-label text-label-sm">Status</span><select id="ja-ad-status" class="h-9 px-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant font-body text-body-sm">${statusOpts}</select></label>`,
      `        <label class="flex flex-col gap-1"><span class="font-label text-label-sm">Recruiter / HR Contact</span><input id="ja-ad-contact" type="text" value="${esc(app.contactName || '')}" placeholder="e.g. Priya Sharma" class="h-9 px-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant font-body text-body-sm"></label>`,
      `        <label class="flex flex-col gap-1"><span class="font-label text-label-sm">Follow-up Reminder Date</span><input id="ja-ad-followup" type="date" value="${esc(app.followUpDate || '')}" class="h-9 px-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant font-mono text-mono-sm"></label>`,
      `        <label class="flex flex-col gap-1"><span class="font-label text-label-sm">Interview Date</span><input id="ja-ad-interview" type="date" value="${esc(app.interviewDate || '')}" class="h-9 px-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant font-mono text-mono-sm"></label>`,
      '      </div>',
      `      <label class="flex flex-col gap-1"><span class="font-label text-label-sm">Notes (synced to Excel export)</span><textarea id="ja-ad-note" rows="2" class="w-full px-gutter-sm py-gutter-xs rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant font-body text-body-sm">${esc(app.note || '')}</textarea></label>`,
      '      <label class="inline-flex items-center gap-gutter-xs cursor-pointer">',
      `        <input id="ja-ad-starred" type="checkbox"${app.starred ? ' checked' : ''} class="rounded-sm text-light-primary">`,
      '        <span class="font-body text-body-sm text-light-on-surface dark:text-dark-on-surface">Mark as Priority (★)</span>',
      '      </label>',
      '      <div class="flex flex-col gap-gutter-xs">',
      `        <span class="font-label text-label-sm text-light-on-surface dark:text-dark-on-surface">Interview Prep Checklist (${doneSet.size}/${PREP_CHECKLIST_ITEMS.length})</span>`,
      checklistHtml,
      '      </div>',
      '    </div>',
      '    <div class="lg:col-span-6 flex flex-col gap-gutter-sm">',
      '      <div class="flex flex-col gap-gutter-xs">',
      '        <h3 class="font-headline text-headline-sm text-light-on-surface dark:text-dark-on-surface">Autofill Packet</h3>',
      `        <div class="flex flex-col gap-1">${autofillHtml}</div>`,
      '      </div>',
      '      <div class="flex flex-wrap items-center justify-between gap-gutter-xs pt-2 border-t border-light-outline-variant dark:border-dark-outline-variant">',
      '        <h3 class="font-headline text-headline-sm text-light-on-surface dark:text-dark-on-surface">Cover Letter &amp; Outreach Kit</h3>',
      '        <span class="font-mono text-[11px] text-light-on-surface-variant">Built from your real profile</span>',
      '      </div>',
      '      <div class="flex flex-wrap gap-gutter-xs">',
      '        <button type="button" data-kit-tab="coverLetter" class="h-8 px-gutter-sm rounded-sm font-label text-label-sm border">Cover Letter</button>',
      '        <button type="button" data-kit-tab="coldDm" class="h-8 px-gutter-sm rounded-sm font-label text-label-sm border">LinkedIn / DM</button>',
      '        <button type="button" data-kit-tab="followUpEmail" class="h-8 px-gutter-sm rounded-sm font-label text-label-sm border">Follow-Up Email</button>',
      '      </div>',
      '      <textarea id="ja-ad-kit-text" rows="9" class="w-full px-gutter-md py-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant font-mono text-mono-sm text-light-on-surface dark:text-dark-on-surface"></textarea>',
      '      <div class="flex flex-wrap items-center gap-gutter-xs">',
      '        <button type="button" id="ja-ad-copy-kit" class="h-8 px-gutter-md rounded-sm bg-light-secondary dark:bg-dark-secondary text-white font-label text-label-sm inline-flex items-center gap-1"><span class="material-symbols-outlined text-body-md" aria-hidden="true">content_copy</span><span>Copy Text</span></button>',
      '        <button type="button" id="ja-ad-dl-kit" class="h-8 px-gutter-md rounded-sm border border-light-outline-variant dark:border-dark-outline-variant bg-light-surface dark:bg-dark-surface font-label text-label-sm">Download TXT</button>',
      '      </div>',
      '    </div>',
      '  </div>',
      '  <footer class="flex flex-wrap items-center justify-between gap-gutter-sm px-gutter-lg py-gutter-md border-t border-light-outline-variant dark:border-dark-outline-variant">',
      '    <button type="button" id="ja-ad-delete" data-confirm="0" class="h-9 px-gutter-md rounded-sm border border-light-error dark:border-dark-error text-light-error dark:text-dark-error font-label text-label-sm">Delete Application</button>',
      '    <div class="flex items-center gap-gutter-sm">',
      '      <button type="button" id="ja-ad-cancel" class="h-9 px-gutter-md rounded-sm border border-light-outline-variant dark:border-dark-outline-variant bg-light-surface dark:bg-dark-surface font-label text-label-md">Cancel</button>',
      '      <button type="button" id="ja-ad-save" class="h-9 px-gutter-lg rounded-sm bg-light-primary dark:bg-dark-primary text-light-on-primary dark:text-dark-on-primary font-label text-label-md">Save Changes</button>',
      '    </div>',
      '  </footer>',
      '</div>',
    ].join('\n');

    modal.hidden = false;

    const kitTa = modal.querySelector('#ja-ad-kit-text');
    function syncKitTab() {
      modal.querySelectorAll('[data-kit-tab]').forEach(function (btn) {
        const active = btn.getAttribute('data-kit-tab') === activeDetailTab;
        btn.className = active
          ? 'h-8 px-gutter-sm rounded-sm font-label text-label-sm border border-light-primary dark:border-dark-primary bg-light-surface-variant dark:bg-dark-surface-variant text-light-primary dark:text-dark-primary'
          : 'h-8 px-gutter-sm rounded-sm font-label text-label-sm border border-light-outline-variant dark:border-dark-outline-variant bg-light-surface dark:bg-dark-surface text-light-on-surface dark:text-dark-on-surface';
      });
      if (kitTa) kitTa.value = activeDetailKit[activeDetailTab] || (activeDetailTab === 'coverLetter' ? (app.coverLetter || '') : '');
    }

    modal.querySelectorAll('[data-copy-val]').forEach(function (btn) {
      btn.addEventListener('click', function () {
        void copyTextSafe(btn.getAttribute('data-copy-val') || '', 'field');
      });
    });

    const approveBtnEl = modal.querySelector('#ja-ad-approve-btn');
    if (approveBtnEl) {
      approveBtnEl.addEventListener('click', async function () {
        try {
          const data = await api(`/api/applications/${encodeURIComponent(appId)}/approve`, { method: 'POST' });
          appState = data.state;
          renderGlobalChrome();
          renderCurrentPage();
          void openApplicationDetailModal(appId);
          showToast('Approved! Open the real employer form to complete submission.');
        } catch (err) {
          showToast(err.message);
        }
      });
    }

    const verifyBtnEl = modal.querySelector('#ja-ad-verify-btn');
    if (verifyBtnEl) {
      verifyBtnEl.addEventListener('click', async function () {
        const confirmationRef = modal.querySelector('#ja-ad-confirm-ref')?.value?.trim() || '';
        const confirmationUrl = modal.querySelector('#ja-ad-confirm-url')?.value?.trim() || '';
        try {
          const data = await api(`/api/applications/${encodeURIComponent(appId)}/verify-submission`, {
            method: 'POST',
            body: JSON.stringify({ confirmationRef, confirmationUrl }),
          });
          appState = data.state;
          renderGlobalChrome();
          renderCurrentPage();
          void openApplicationDetailModal(appId);
          showToast(`Marked Confirmation Verified for ${app.company}.`);
        } catch (err) {
          showToast(err.message);
        }
      });
    }

    const failBtnEl = modal.querySelector('#ja-ad-fail-btn');
    if (failBtnEl) {
      failBtnEl.addEventListener('click', async function () {
        const reason = modal.querySelector('#ja-ad-fail-reason')?.value?.trim() || 'Could not submit on employer form.';
        try {
          const data = await api(`/api/applications/${encodeURIComponent(appId)}/fail`, {
            method: 'POST',
            body: JSON.stringify({ reason }),
          });
          appState = data.state;
          renderGlobalChrome();
          renderCurrentPage();
          void openApplicationDetailModal(appId);
          showToast(`Marked ${app.company} as Failed.`);
        } catch (err) {
          showToast(err.message);
        }
      });
    }

    modal.querySelector('#ja-ad-close').addEventListener('click', function () { modal.hidden = true; });
    modal.querySelector('#ja-ad-cancel').addEventListener('click', function () { modal.hidden = true; });
    modal.querySelectorAll('[data-kit-tab]').forEach(function (btn) {
      btn.addEventListener('click', function () {
        if (kitTa) activeDetailKit[activeDetailTab] = kitTa.value;
        activeDetailTab = btn.getAttribute('data-kit-tab') || 'coverLetter';
        syncKitTab();
      });
    });
    modal.querySelector('#ja-ad-copy-kit').addEventListener('click', function () {
      void copyTextSafe(kitTa?.value || '', activeDetailTab === 'coverLetter' ? 'cover letter' : activeDetailTab === 'coldDm' ? 'outreach DM' : 'follow-up email');
    });
    modal.querySelector('#ja-ad-dl-kit').addEventListener('click', function () {
      const slug = `${app.company}_${app.role}_${activeDetailTab}`.replace(/[^a-zA-Z0-9_-]+/g, '_').slice(0, 60);
      downloadPlainTextFile(`${slug}.txt`, kitTa?.value || '');
    });
    modal.querySelector('#ja-ad-save').addEventListener('click', async function () {
      const checked = Array.from(modal.querySelectorAll('.ja-ad-prep-cb:checked')).map(function (c) { return c.value; });
      try {
        const data = await api(`/api/applications/${encodeURIComponent(appId)}`, {
          method: 'PATCH',
          body: JSON.stringify({
            status: modal.querySelector('#ja-ad-status').value,
            contactName: modal.querySelector('#ja-ad-contact').value,
            followUpDate: modal.querySelector('#ja-ad-followup').value,
            interviewDate: modal.querySelector('#ja-ad-interview').value,
            note: modal.querySelector('#ja-ad-note').value,
            starred: modal.querySelector('#ja-ad-starred').checked,
            prepChecklist: checked,
          }),
        });
        appState = data.state;
        modal.hidden = true;
        renderGlobalChrome();
        renderCurrentPage();
        showToast(`Saved updates for ${app.company} (${data.application.status}).`);
      } catch (err) {
        showToast(err.message);
      }
    });
    const delBtn = modal.querySelector('#ja-ad-delete');
    delBtn.addEventListener('click', async function () {
      if (delBtn.getAttribute('data-confirm') !== '1') {
        delBtn.setAttribute('data-confirm', '1');
        delBtn.textContent = 'Confirm Delete';
        delBtn.className = 'h-9 px-gutter-md rounded-sm bg-light-error dark:bg-dark-error text-white font-label text-label-sm';
        return;
      }
      try {
        const data = await api(`/api/applications/${encodeURIComponent(appId)}`, { method: 'DELETE' });
        appState = data.state;
        modal.hidden = true;
        renderGlobalChrome();
        renderCurrentPage();
        showToast(`Removed ${app.company} from tracker.`);
      } catch (err) {
        showToast(err.message);
      }
    });

    try {
      const kitData = await api(`/api/applications/${encodeURIComponent(appId)}/kit`, { method: 'POST' });
      activeDetailKit = kitData.kit || activeDetailKit;
      syncKitTab();
    } catch {
      syncKitTab();
    }
  }

  async function openDomainOutreachModal(domainSlug) {
    const domain = (appState?.domains || []).find(function (d) { return d.slug === domainSlug; });
    try {
      const data = await api('/api/outreach/kit', {
        method: 'POST',
        body: JSON.stringify({
          domainSlug,
          company: '[Target Company]',
          role: domain?.targetRole || 'Software Engineer',
        }),
      });
      activeDetailKit = data.kit || activeDetailKit;
      let modal = document.getElementById('ja-domain-kit-modal');
      if (!modal) {
        modal = document.createElement('div');
        modal.id = 'ja-domain-kit-modal';
        modal.setAttribute('role', 'dialog');
        modal.setAttribute('aria-modal', 'true');
        modal.className = 'fixed inset-0 z-50 flex items-center justify-center p-gutter-md bg-light-on-surface/55 dark:bg-dark-surface-container-lowest/85';
        modal.innerHTML = [
          '<div class="w-full max-w-2xl bg-light-surface-container-lowest dark:bg-dark-surface-container-low border border-light-outline-variant dark:border-dark-outline-variant rounded-md p-gutter-lg flex flex-col gap-gutter-md">',
          '  <header class="flex items-start justify-between gap-gutter-sm">',
          `    <div><h2 class="font-headline text-headline-sm text-light-on-surface dark:text-dark-on-surface">Cover Letter &amp; Outreach Templates</h2><p id="ja-dk-sub" class="font-body text-body-sm text-light-on-surface-variant"></p></div>`,
          '    <button type="button" id="ja-dk-close" class="w-8 h-8 inline-flex items-center justify-center rounded-sm hover:bg-light-surface-container"><span class="material-symbols-outlined text-body-lg" aria-hidden="true">close</span></button>',
          '  </header>',
          '  <div class="flex flex-wrap gap-gutter-xs">',
          '    <button type="button" data-dk-tab="coverLetter" class="h-8 px-gutter-sm rounded-sm font-label text-label-sm border">Cover Letter</button>',
          '    <button type="button" data-dk-tab="coldDm" class="h-8 px-gutter-sm rounded-sm font-label text-label-sm border">LinkedIn / DM</button>',
          '    <button type="button" data-dk-tab="followUpEmail" class="h-8 px-gutter-sm rounded-sm font-label text-label-sm border">Follow-Up Email</button>',
          '  </div>',
          '  <textarea id="ja-dk-text" rows="12" class="w-full px-gutter-md py-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant font-mono text-mono-sm"></textarea>',
          '  <div class="flex items-center justify-end gap-gutter-sm">',
          '    <button type="button" id="ja-dk-copy" class="h-9 px-gutter-md rounded-sm bg-light-primary dark:bg-dark-primary text-light-on-primary dark:text-dark-on-primary font-label text-label-sm">Copy Text</button>',
          '    <button type="button" id="ja-dk-dl" class="h-9 px-gutter-md rounded-sm border border-light-outline-variant dark:border-dark-outline-variant font-label text-label-sm">Download TXT</button>',
          '  </div>',
          '</div>',
        ].join('\n');
        document.body.appendChild(modal);
        modal.querySelector('#ja-dk-close').addEventListener('click', function () { modal.hidden = true; });
        modal.addEventListener('click', function (e) { if (e.target === modal) modal.hidden = true; });
      }
      let curTab = 'coverLetter';
      const ta = modal.querySelector('#ja-dk-text');
      const sub = modal.querySelector('#ja-dk-sub');
      if (sub) sub.textContent = `Ready-to-send templates tailored for ${domain?.name || domainSlug} using your verified profile.`;
      function syncDk() {
        modal.querySelectorAll('[data-dk-tab]').forEach(function (b) {
          const active = b.getAttribute('data-dk-tab') === curTab;
          b.className = active
            ? 'h-8 px-gutter-sm rounded-sm font-label text-label-sm border border-light-primary bg-light-surface-variant text-light-primary'
            : 'h-8 px-gutter-sm rounded-sm font-label text-label-sm border border-light-outline-variant bg-light-surface text-light-on-surface';
        });
        if (ta) ta.value = activeDetailKit[curTab] || '';
      }
      modal.querySelectorAll('[data-dk-tab]').forEach(function (b) {
        b.onclick = function () {
          if (ta) activeDetailKit[curTab] = ta.value;
          curTab = b.getAttribute('data-dk-tab') || 'coverLetter';
          syncDk();
        };
      });
      modal.querySelector('#ja-dk-copy').onclick = function () { void copyTextSafe(ta?.value || '', curTab); };
      modal.querySelector('#ja-dk-dl').onclick = function () { downloadPlainTextFile(`${domainSlug}_${curTab}.txt`, ta?.value || ''); };
      modal.hidden = false;
      syncDk();
    } catch (err) {
      showToast(err.message || 'Could not generate outreach kit.');
    }
  }

  function formatBytes(bytes) {
    const n = Number(bytes) || 0;
    if (n <= 0) return '0 KB';
    if (n < 1024) return `${n} B`;
    if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KB`;
    return `${(n / (1024 * 1024)).toFixed(2)} MB`;
  }

  function openResumePdfModal(resumeId) {
    ensureModals();
    const resume = (appState?.resumes || []).find(function (r) { return r.id === resumeId; });
    if (!resume) return;
    const modal = document.getElementById('ja-pdf-modal');
    const titleEl = modal.querySelector('#ja-pdf-title');
    const subEl = modal.querySelector('#ja-pdf-subtitle');
    const dlEl = modal.querySelector('#ja-pdf-dl-link');
    const frameEl = modal.querySelector('#ja-pdf-frame');
    const pdfName = resume.pdfFileName || `${String(resume.name || 'Resume').replace(/\.[^.]+$/, '')}.pdf`;
    titleEl.textContent = pdfName;
    const meta = [];
    if (resume.domainName) meta.push(resume.domainName);
    if (resume.domainScore != null) meta.push(`Score ${resume.domainScore}/100`);
    if (resume.atsScore != null) meta.push(`ATS ${resume.atsScore}/100`);
    if (resume.pdfSize) meta.push(formatBytes(resume.pdfSize));
    subEl.textContent = meta.join(' · ') || 'Stored ATS-friendly PDF';
    dlEl.href = `/api/resumes/${encodeURIComponent(resume.id)}/download?format=pdf`;
    frameEl.src = `/api/resumes/${encodeURIComponent(resume.id)}/pdf`;
    modal.hidden = false;
  }

  function openResumePreviewModal(resumeId) {
    ensureModals();
    const resume = (appState?.resumes || []).find(function (r) { return r.id === resumeId; });
    if (!resume) return;

    const modal = document.getElementById('ja-resume-preview-modal');
    modal.querySelector('#ja-rp-title').textContent = resume.name;
    modal.querySelector('#ja-rp-subtitle').textContent = `${resume.domainName || 'General'} · ${resume.targetRole || 'Resume'} · ${resume.approvalStatus || 'Approved'}${resume.pdfSize ? ` · PDF ${formatBytes(resume.pdfSize)}` : ''}`;
    modal.querySelector('#ja-rp-dl-pdf').href = `/api/resumes/${encodeURIComponent(resume.id)}/download?format=pdf`;
    modal.querySelector('#ja-rp-dl-docx').href = `/api/resumes/${encodeURIComponent(resume.id)}/download?format=docx`;
    modal.querySelector('#ja-rp-dl-txt').href = `/api/resumes/${encodeURIComponent(resume.id)}/download?format=txt`;
    const viewPdfBtn = modal.querySelector('#ja-rp-view-pdf');
    if (viewPdfBtn) {
      viewPdfBtn.onclick = function () {
        modal.hidden = true;
        openResumePdfModal(resume.id);
      };
    }

    const approveBtn = modal.querySelector('#ja-rp-approve');
    approveBtn.hidden = resume.approvalStatus === 'Approved' && resume.primary;
    approveBtn.onclick = async function () {
      try {
        const data = await api(`/api/resumes/${encodeURIComponent(resume.id)}/approve`, { method: 'POST' });
        appState = data.state;
        modal.hidden = true;
        renderGlobalChrome();
        renderCurrentPage();
        showToast(`"${resume.name}" approved and set active for ${resume.domainName || 'matching'} applications.`);
      } catch (err) {
        showToast(err.message);
      }
    };

    const applyDomainBtn = modal.querySelector('#ja-rp-apply-domain');
    applyDomainBtn.onclick = function () {
      modal.hidden = true;
      openApplyNowModal(null, resume.domainSlug || appState.selectedDomain || '');
    };

    const matchedChips = (resume.matchedKeywords || []).map(function (k) {
      return `<span class="px-gutter-sm py-0.5 rounded-sm bg-light-success-container dark:bg-dark-success-container text-light-on-success-container dark:text-dark-on-success-container font-mono text-mono-sm">${esc(k)}</span>`;
    }).join('');
    const missingChips = (resume.missingKeywords || []).map(function (k) {
      return `<span class="px-gutter-sm py-0.5 rounded-sm bg-light-warning-container dark:bg-dark-warning-container text-light-on-warning-container dark:text-dark-on-warning-container font-mono text-mono-sm">${esc(k)}</span>`;
    }).join('');
    const checksHtml = (resume.atsChecks || []).map(function (c) {
      const icon = c.passed ? 'check_circle' : 'error';
      const cls = c.passed ? 'text-light-success dark:text-dark-success' : 'text-light-warning dark:text-dark-warning';
      return `<div class="flex items-center gap-gutter-xs font-body text-body-sm text-light-on-surface dark:text-dark-on-surface"><span class="material-symbols-outlined text-body-md ${cls}">${icon}</span><span>${esc(c.label)}</span></div>`;
    }).join('');
    const suggestionsHtml = (resume.suggestions || []).map(function (s) {
      return `<li class="font-body text-body-sm text-light-on-surface-variant dark:text-dark-on-surface-variant">${esc(s)}</li>`;
    }).join('');

    modal.querySelector('#ja-rp-body').innerHTML = [
      '<div class="grid grid-cols-2 sm:grid-cols-4 gap-gutter-sm">',
      `  <div class="p-gutter-sm rounded-sm bg-light-surface-container-low dark:bg-dark-surface-container border border-light-outline-variant dark:border-dark-outline-variant"><p class="font-label text-label-sm text-light-on-surface-variant dark:text-dark-on-surface-variant">ATS Score</p><p class="font-headline text-headline-md text-light-success dark:text-dark-success tabular-nums">${esc(resume.atsScore ?? 0)}/100</p></div>`,
      `  <div class="p-gutter-sm rounded-sm bg-light-surface-container-low dark:bg-dark-surface-container border border-light-outline-variant dark:border-dark-outline-variant"><p class="font-label text-label-sm text-light-on-surface-variant dark:text-dark-on-surface-variant">JD Match</p><p class="font-headline text-headline-md text-light-secondary dark:text-dark-secondary tabular-nums">${esc(resume.jdMatchScore ?? 0)}%</p></div>`,
      `  <div class="p-gutter-sm rounded-sm bg-light-surface-container-low dark:bg-dark-surface-container border border-light-outline-variant dark:border-dark-outline-variant"><p class="font-label text-label-sm text-light-on-surface-variant dark:text-dark-on-surface-variant">Matched Keywords</p><p class="font-headline text-headline-md text-light-on-surface dark:text-dark-on-surface tabular-nums">${(resume.matchedKeywords || []).length}</p></div>`,
      `  <div class="p-gutter-sm rounded-sm bg-light-surface-container-low dark:bg-dark-surface-container border border-light-outline-variant dark:border-dark-outline-variant"><p class="font-label text-label-sm text-light-on-surface-variant dark:text-dark-on-surface-variant">Apps Used</p><p class="font-headline text-headline-md text-light-on-surface dark:text-dark-on-surface tabular-nums">${esc(resume.appsUsed || 0)}</p></div>`,
      '</div>',
      matchedChips ? `<div class="flex flex-col gap-gutter-xs"><span class="font-label text-label-sm text-light-on-surface dark:text-dark-on-surface">Verified matched keywords</span><div class="flex flex-wrap gap-gutter-xs">${matchedChips}</div></div>` : '',
      missingChips ? `<div class="flex flex-col gap-gutter-xs"><span class="font-label text-label-sm text-light-on-surface dark:text-dark-on-surface">Missing domain/JD keywords (add only if truthful)</span><div class="flex flex-wrap gap-gutter-xs">${missingChips}</div></div>` : '',
      checksHtml ? `<div class="grid grid-cols-1 sm:grid-cols-2 gap-gutter-xs p-gutter-sm rounded-sm bg-light-surface-container-low dark:bg-dark-surface-container border border-light-outline-variant dark:border-dark-outline-variant">${checksHtml}</div>` : '',
      suggestionsHtml ? `<div class="flex flex-col gap-gutter-xs"><span class="font-label text-label-sm text-light-on-surface dark:text-dark-on-surface">Optimization tips</span><ul class="list-disc pl-5 flex flex-col gap-1">${suggestionsHtml}</ul></div>` : '',
      '<div class="flex flex-col gap-gutter-xs">',
      '  <span class="font-label text-label-sm text-light-on-surface dark:text-dark-on-surface">Single-column ATS-parseable resume text</span>',
      `  <pre class="whitespace-pre-wrap break-words p-gutter-md rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant font-mono text-mono-sm text-light-on-surface dark:text-dark-on-surface max-h-72 overflow-y-auto">${esc(resume.atsText || 'No parsed text yet.')}</pre>`,
      '</div>',
    ].join('\n');

    modal.hidden = false;
  }

  function updateApplyModalButtonLabel(countVal) {
    const btn = document.getElementById('ja-am-submit');
    if (!btn) return;
    const n = Math.max(1, Math.min(20, Number(countVal) || 1));
    btn.textContent = `Prepare ${n} Real Application${n === 1 ? '' : 's'}`;
  }

  function renderVerificationSteps(stepsEl, steps) {
    if (!stepsEl) return;
    if (!Array.isArray(steps) || steps.length === 0) {
      stepsEl.hidden = true;
      return;
    }
    stepsEl.hidden = false;
    stepsEl.innerHTML = steps.map(function (s) {
      const ok = s.ok === true;
      const icon = ok ? 'check_circle' : (s.ok === false ? 'error' : 'info');
      const color = ok
        ? 'text-light-success dark:text-dark-success'
        : (s.ok === false ? 'text-light-error dark:text-dark-error' : 'text-light-warning dark:text-dark-warning');
      return `<div class="flex items-start gap-gutter-xs font-body text-body-sm text-light-on-surface dark:text-dark-on-surface"><span class="material-symbols-outlined text-body-md ${color} shrink-0">${icon}</span><span><strong>${esc(s.step)}:</strong> ${esc(s.detail)}</span></div>`;
    }).join('');
  }

  function renderNaukriPanelInModal(modal, portal) {
    const wrap = modal.querySelector('#ja-pm-naukri-auth');
    if (!wrap) return;
    const isNaukri = portal.slug === 'naukri';
    wrap.hidden = !isNaukri;
    if (!isNaukri) return;
    const pill = modal.querySelector('#ja-pm-naukri-state-pill');
    const authState = portal.authState || 'Not Connected';
    if (pill) {
      pill.textContent = authState;
      pill.className = `px-2 py-0.5 rounded-sm font-mono text-[11px] ${sourceBadgeClass(authState)}`;
    }
    const metaEl = modal.querySelector('#ja-pm-naukri-meta');
    if (metaEl) {
      const sm = portal.sessionMeta || {};
      const parts = [];
      parts.push(sm.hasStoredSession ? `Encrypted session: ${sm.cookieCount} cookie(s) (fp: ${sm.sessionFingerprint || 'n/a'})` : 'No session cookies stored yet');
      if (portal.automationBlocked && portal.blockProvider) {
        parts.push(`Blocked by ${portal.blockProvider}${portal.blockRef ? ` ${portal.blockRef}` : ''}`);
      }
      if (portal.lastVerifiedAt) {
        parts.push(`Last checked: ${new Date(portal.lastVerifiedAt).toLocaleString()}`);
      }
      metaEl.textContent = parts.join(' · ');
    }
    const clearBtn = modal.querySelector('#ja-pm-naukri-clear-session');
    if (clearBtn) clearBtn.hidden = !portal.sessionMeta?.hasStoredSession;
  }

  function openPortalModal(portalNameOrSlug) {
    ensureModals();
    const portal = getPortalByNameOrSlug(portalNameOrSlug);
    if (!portal) return;
    activePortalModalSlug = portal.slug;

    const modal = document.getElementById('ja-portal-modal');
    const isNaukri = portal.slug === 'naukri';
    const isApi = portal.mode === 'api' || portal.slug === 'direct-ats';
    const currentState = portal.authState || portal.integrationStatus || 'Not Connected';

    modal.querySelector('#ja-pm-title').textContent = isNaukri
      ? `Naukri Authentication (${currentState})`
      : (portal.connected ? `Manage ${portal.name}` : `Connect ${portal.name}`);
    modal.querySelector('#ja-pm-subtitle').textContent = `${portal.module} · ${portal.modeLabel}`;
    modal.querySelector('#ja-pm-email').value = portal.accountEmail && portal.accountEmail !== 'Public API' ? portal.accountEmail : '';
    modal.querySelector('#ja-pm-method').value = portal.connectionMethod || (portal.mode === 'api' ? 'public_api' : 'browser_session');
    modal.querySelector('#ja-pm-url').value = portal.portalUrl || '';
    modal.querySelector('#ja-pm-token').value = '';
    modal.querySelector('#ja-pm-token-wrap').hidden = isNaukri || modal.querySelector('#ja-pm-method').value !== 'session_token';
    modal.querySelector('#ja-pm-email-wrap').hidden = portal.mode === 'api';
    modal.querySelector('#ja-pm-autoselect').checked = portal.selected !== false;

    const banner = modal.querySelector('#ja-pm-status-banner');
    if (currentState && currentState !== 'Not Connected' && currentState !== 'Not connected') {
      banner.hidden = false;
      banner.className = `px-gutter-md py-gutter-sm rounded-sm font-body text-body-sm ${sourceBadgeClass(currentState)}`;
      banner.textContent = `${currentState} · ${portal.lastSyncMessage || 'Status recorded.'}`;
    } else {
      banner.hidden = true;
    }

    renderNaukriPanelInModal(modal, portal);
    renderVerificationSteps(modal.querySelector('#ja-pm-steps'), portal.lastVerificationSteps || []);

    modal.querySelector('#ja-pm-error').hidden = true;
    modal.querySelector('#ja-pm-disconnect').hidden = !portal.connected && !portal.accountEmail && !portal.sessionMeta?.hasStoredSession;
    modal.querySelector('#ja-pm-verify').hidden = false;
    modal.querySelector('#ja-pm-submit').textContent = isApi ? 'Test & Verify Live API' : (isNaukri ? 'Save Config' : 'Save Guided Config');
    modal.querySelector('#ja-pm-submit').disabled = false;
    modal.hidden = false;
  }

  async function startNaukriAuthFlow() {
    const modal = document.getElementById('ja-portal-modal');
    const errEl = modal.querySelector('#ja-pm-error');
    const btn = modal.querySelector('#ja-pm-naukri-start');
    errEl.hidden = true;
    btn.disabled = true;
    btn.textContent = 'Running browser check...';
    try {
      const data = await api('/api/portals/naukri/start-auth', { method: 'POST' });
      appState = data.state;
      renderNaukriPanelInModal(modal, data.portal);
      renderVerificationSteps(modal.querySelector('#ja-pm-steps'), data.probe?.steps || []);
      const banner = modal.querySelector('#ja-pm-status-banner');
      banner.hidden = false;
      banner.className = `px-gutter-md py-gutter-sm rounded-sm font-body text-body-sm ${sourceBadgeClass(data.portal.authState)}`;
      banner.textContent = `${data.portal.authState} · ${data.portal.lastSyncMessage}`;
      modal.querySelector('#ja-pm-title').textContent = `Naukri Authentication (${data.portal.authState})`;
      renderGlobalChrome();
      renderCurrentPage();
      showToast(`Naukri: ${data.portal.authState}`);
      // Provide a safe direct link inside the banner if user wants to open Naukri login manually (never window.open)
      if (data.loginUrl) {
        const linkHtml = document.createElement('a');
        linkHtml.href = data.loginUrl;
        linkHtml.target = '_blank';
        linkHtml.rel = 'noopener noreferrer';
        linkHtml.className = 'underline font-label ml-1';
        linkHtml.textContent = 'Open Naukri Login ↗';
        banner.appendChild(linkHtml);
      }
    } catch (err) {
      errEl.hidden = false;
      errEl.textContent = err.message;
    } finally {
      btn.disabled = false;
      btn.textContent = '1. Start Browser Login ↗';
    }
  }

  async function importNaukriSession() {
    const modal = document.getElementById('ja-portal-modal');
    const errEl = modal.querySelector('#ja-pm-error');
    const ta = modal.querySelector('#ja-pm-naukri-cookies');
    const btn = modal.querySelector('#ja-pm-naukri-import');
    const raw = (ta?.value || '').trim();
    if (!raw) {
      errEl.hidden = false;
      errEl.textContent = 'Paste *.naukri.com cookies JSON (from Local Helper) or Cookie header string first.';
      return;
    }
    errEl.hidden = true;
    btn.disabled = true;
    btn.textContent = 'Encrypting & verifying...';
    try {
      const data = await api('/api/portals/naukri/session', {
        method: 'POST',
        body: JSON.stringify({ cookies: raw }),
      });
      if (ta) ta.value = '';
      appState = data.state;
      renderNaukriPanelInModal(modal, data.portal);
      renderVerificationSteps(modal.querySelector('#ja-pm-steps'), data.verify?.steps || data.portal.lastVerificationSteps || []);
      const banner = modal.querySelector('#ja-pm-status-banner');
      banner.hidden = false;
      banner.className = `px-gutter-md py-gutter-sm rounded-sm font-body text-body-sm ${sourceBadgeClass(data.portal.authState)}`;
      banner.textContent = `${data.portal.authState} · ${data.portal.lastSyncMessage}`;
      modal.querySelector('#ja-pm-title').textContent = `Naukri Authentication (${data.portal.authState})`;
      modal.querySelector('#ja-pm-disconnect').hidden = false;
      renderGlobalChrome();
      renderCurrentPage();
      showToast(`Naukri: ${data.portal.authState}`);
    } catch (err) {
      errEl.hidden = false;
      errEl.textContent = err.message;
    } finally {
      btn.disabled = false;
      btn.textContent = 'Encrypt & Verify Session';
    }
  }

  async function clearNaukriSessionOnly() {
    const modal = document.getElementById('ja-portal-modal');
    try {
      const data = await api('/api/portals/naukri/disconnect', {
        method: 'POST',
        body: JSON.stringify({ keepConfig: true }),
      });
      appState = data.state;
      renderNaukriPanelInModal(modal, data.portal);
      modal.querySelector('#ja-pm-steps').hidden = true;
      const banner = modal.querySelector('#ja-pm-status-banner');
      banner.hidden = false;
      banner.className = `px-gutter-md py-gutter-sm rounded-sm font-body text-body-sm ${sourceBadgeClass(data.portal.authState)}`;
      banner.textContent = `${data.portal.authState} · ${data.portal.lastSyncMessage}`;
      modal.querySelector('#ja-pm-title').textContent = `Naukri Authentication (${data.portal.authState})`;
      renderGlobalChrome();
      renderCurrentPage();
      showToast('Encrypted Naukri session cleared.');
    } catch (err) {
      showToast(err.message);
    }
  }

  async function submitPortalConnect(e) {
    e.preventDefault();
    if (!activePortalModalSlug) return;
    const modal = document.getElementById('ja-portal-modal');
    const errEl = modal.querySelector('#ja-pm-error');
    const stepsEl = modal.querySelector('#ja-pm-steps');
    const submitBtn = modal.querySelector('#ja-pm-submit');

    errEl.hidden = true;
    submitBtn.disabled = true;
    submitBtn.textContent = 'Saving...';

    const payload = {
      accountEmail: modal.querySelector('#ja-pm-email').value.trim(),
      connectionMethod: modal.querySelector('#ja-pm-method').value,
      portalUrl: modal.querySelector('#ja-pm-url').value.trim(),
      autoSelect: modal.querySelector('#ja-pm-autoselect').checked,
    };

    try {
      const data = await api(`/api/portals/${encodeURIComponent(activePortalModalSlug)}/connect`, {
        method: 'POST',
        body: JSON.stringify(payload),
      });
      appState = data.state;

      renderVerificationSteps(stepsEl, data.steps || []);
      renderNaukriPanelInModal(modal, data.portal);

      const banner = modal.querySelector('#ja-pm-status-banner');
      const st = data.portal.authState || data.portal.integrationStatus;
      banner.hidden = false;
      banner.className = `px-gutter-md py-gutter-sm rounded-sm font-body text-body-sm ${sourceBadgeClass(st)}`;
      banner.textContent = `${data.portal.name}: ${st} — ${data.portal.lastSyncMessage}`;
      if (data.portal.slug === 'naukri') {
        modal.querySelector('#ja-pm-title').textContent = `Naukri Authentication (${st})`;
      }
      showToast(`${data.portal.name}: ${st}`);

      modal.querySelector('#ja-pm-disconnect').hidden = false;
      modal.querySelector('#ja-pm-verify').hidden = false;
      submitBtn.disabled = false;
      submitBtn.textContent = data.guidedOnly ? (data.portal.slug === 'naukri' ? 'Save Config' : 'Save Guided Config') : 'Re-verify Live API';

      renderGlobalChrome();
      renderCurrentPage();
    } catch (err) {
      errEl.hidden = false;
      errEl.textContent = err.message;
      submitBtn.disabled = false;
      submitBtn.textContent = 'Save Config';
    }
  }

  async function submitPortalVerify() {
    if (!activePortalModalSlug) return;
    const modal = document.getElementById('ja-portal-modal');
    const errEl = modal.querySelector('#ja-pm-error');
    const banner = modal.querySelector('#ja-pm-status-banner');
    const verifyBtn = modal.querySelector('#ja-pm-verify');
    errEl.hidden = true;
    verifyBtn.disabled = true;
    verifyBtn.textContent = 'Verifying...';
    try {
      const data = await api(`/api/portals/${encodeURIComponent(activePortalModalSlug)}/verify`, { method: 'POST' });
      appState = data.state;
      const st = data.portal.authState || data.portal.integrationStatus;
      banner.hidden = false;
      banner.className = `px-gutter-md py-gutter-sm rounded-sm font-body text-body-sm ${sourceBadgeClass(st)}`;
      banner.textContent = `${st}: ${data.portal.lastSyncMessage}`;
      renderNaukriPanelInModal(modal, data.portal);
      renderVerificationSteps(modal.querySelector('#ja-pm-steps'), data.steps || data.probe?.steps || []);
      if (data.portal.slug === 'naukri') {
        modal.querySelector('#ja-pm-title').textContent = `Naukri Authentication (${st})`;
      }
      renderGlobalChrome();
      renderCurrentPage();
      showToast(`${data.portal.name}: ${st}`);
    } catch (err) {
      errEl.hidden = false;
      errEl.textContent = err.message;
    } finally {
      verifyBtn.disabled = false;
      verifyBtn.textContent = 'Re-verify';
    }
  }

  async function submitPortalDisconnect() {
    if (!activePortalModalSlug) return;
    const modal = document.getElementById('ja-portal-modal');
    try {
      const data = await api(`/api/portals/${encodeURIComponent(activePortalModalSlug)}/disconnect`, { method: 'POST' });
      appState = data.state;
      modal.hidden = true;
      renderGlobalChrome();
      renderCurrentPage();
      showToast(`${data.portal.name} disconnected & session cleared.`);
    } catch (err) {
      const errEl = modal.querySelector('#ja-pm-error');
      errEl.hidden = false;
      errEl.textContent = err.message;
    }
  }

  function openApplyNowModal(preselectedPortalName = null, preselectedDomainSlug = null) {
    ensureModals();
    activeApplyModalPortal = preselectedPortalName;
    const modal = document.getElementById('ja-apply-modal');
    const connected = (appState?.portals || []).filter(function (p) { return p.connected; });
    const noPortals = modal.querySelector('#ja-am-no-portals');
    const form = modal.querySelector('#ja-am-form');
    const portalsBox = modal.querySelector('#ja-am-portals');
    const domainSelect = modal.querySelector('#ja-am-domain');
    const errEl = modal.querySelector('#ja-am-error');
    const resEl = modal.querySelector('#ja-am-result');

    errEl.hidden = true;
    resEl.hidden = true;

    if (domainSelect) {
      const targetDomain = preselectedDomainSlug !== null ? preselectedDomainSlug : (appState?.selectedDomain || '');
      const opts = ['<option value="">All domains (use overall match score)</option>'];
      (appState?.domains || []).forEach(function (d) {
        const selected = d.slug === targetDomain ? ' selected' : '';
        opts.push(`<option value="${esc(d.slug)}"${selected}>${esc(d.name)} — ${esc(d.targetRole)}</option>`);
      });
      domainSelect.innerHTML = opts.join('');
      updateApplyModalResumeNote();
    }

    const liveJobs = (appState?.discoveredJobs || []).filter(function (j) { return Boolean(j.isLive); });
    const portalsSet = Array.from(new Set(liveJobs.map(function (j) { return j.portal; }).filter(Boolean))).sort();

    if (liveJobs.length === 0) {
      noPortals.hidden = false;
      modal.querySelector('#ja-am-submit').disabled = true;
      portalsBox.innerHTML = '';
    } else {
      noPortals.hidden = true;
      modal.querySelector('#ja-am-submit').disabled = false;
      portalsBox.innerHTML = portalsSet.map(function (pName) {
        const checked = !preselectedPortalName || pName === preselectedPortalName;
        const cnt = liveJobs.filter(function (j) { return j.portal === pName; }).length;
        return [
          '<label class="flex items-center justify-between gap-gutter-sm px-gutter-sm py-gutter-xs rounded-sm border border-light-outline-variant dark:border-dark-outline-variant bg-light-surface-container-low dark:bg-dark-surface-container cursor-pointer">',
          `  <span class="inline-flex items-center gap-1.5"><input type="checkbox" class="ja-am-portal-cb rounded-sm border-light-outline text-light-primary focus:ring-light-primary" value="${esc(pName)}" ${checked ? 'checked' : ''}><span class="font-label text-label-sm text-light-on-surface dark:text-dark-on-surface">${esc(pName)}</span></span>`,
          `  <span class="font-mono text-[11px] text-light-on-surface-variant">${cnt}</span>`,
          '</label>',
        ].join('');
      }).join('');
    }

    const sched = appState?.scheduler || { enabled: false, maxDailyTarget: 50, nextRunLabel: 'Scheduler idle' };
    const m = appState?.metrics || {};
    modal.querySelector('#ja-am-schedule-note').textContent =
      `${liveJobs.length} live jobs ready · ${m.applicationsVerified || 0} verified submitted · ${m.applicationsAwaitingApproval || 0} awaiting approval`;
    form.hidden = false;
    updateApplyModalButtonLabel(modal.querySelector('#ja-am-count').value);
    modal.hidden = false;
  }

  async function submitApplyNow(e) {
    e.preventDefault();
    const modal = document.getElementById('ja-apply-modal');
    const errEl = modal.querySelector('#ja-am-error');
    const resEl = modal.querySelector('#ja-am-result');
    const submitBtn = modal.querySelector('#ja-am-submit');

    const selectedPortals = Array.from(modal.querySelectorAll('.ja-am-portal-cb:checked')).map(function (el) {
      return el.value;
    });

    errEl.hidden = true;
    resEl.hidden = true;
    submitBtn.disabled = true;
    submitBtn.textContent = 'Preparing...';

    try {
      const payload = {
        count: Number(modal.querySelector('#ja-am-count').value) || 5,
        portals: selectedPortals,
        domainSlug: modal.querySelector('#ja-am-domain')?.value || '',
        minScore: Number(modal.querySelector('#ja-am-score').value) || 0,
        allowExceedDailyLimit: true,
        requireApproval: true,
        trigger: 'apply_now',
      };
      const data = await api('/api/applications/apply-now', {
        method: 'POST',
        body: JSON.stringify(payload),
      });
      appState = data.state;

      resEl.hidden = false;
      resEl.innerHTML = [
        `<strong class="font-label text-label-md">Prepared ${data.awaitingApprovalCount} real application${data.awaitingApprovalCount === 1 ? '' : 's'} (0 submitted until verified)</strong>`,
        `<span class="font-body text-body-sm">${data.failedCount} failed URL check · Resume: ${esc(data.resumeUsed || '')}. Open Application Tracker to approve, open each real form, and record confirmation.</span>`,
      ].join('');

      const m = appState.metrics || {};
      modal.querySelector('#ja-am-schedule-note').textContent =
        `${m.liveJobsDiscovered || 0} live jobs · ${m.applicationsVerified || 0} verified submitted · ${m.applicationsAwaitingApproval || 0} awaiting approval`;

      renderGlobalChrome();
      renderCurrentPage();
      showToast(`Prepared ${data.awaitingApprovalCount} application(s) for review (${data.failedCount} unreachable).`);
    } catch (err) {
      errEl.hidden = false;
      errEl.textContent = err.message;
    } finally {
      submitBtn.disabled = false;
      updateApplyModalButtonLabel(modal.querySelector('#ja-am-count').value);
    }
  }

  // --- Global Header & Sidebar Sync ---

  function renderGlobalChrome() {
    if (!appState) return;
    const connectedCount = appState.connectedCount || 0;
    const sched = appState.scheduler;
    const daily = appState.dailyCounters;

    // Header: Inject Apply Now button right beside Start Auto-Apply on every page.
    const startBtn = document.getElementById('start-automation-btn');
    if (startBtn && !document.getElementById('header-apply-now-btn')) {
      const applyBtn = document.createElement('button');
      applyBtn.id = 'header-apply-now-btn';
      applyBtn.type = 'button';
      applyBtn.className = 'inline-flex items-center justify-center gap-gutter-xs h-9 px-gutter-md rounded-sm border border-light-primary dark:border-dark-primary bg-light-surface-variant dark:bg-dark-surface-variant text-light-primary dark:text-dark-primary hover:bg-light-primary hover:text-light-on-primary dark:hover:bg-dark-primary dark:hover:text-dark-on-primary transition-colors duration-state-change shrink-0';
      applyBtn.innerHTML = '<span class="material-symbols-outlined text-body-lg" aria-hidden="true">bolt</span><span class="font-label text-label-lg whitespace-nowrap">Apply Now</span>';
      startBtn.parentElement.insertBefore(applyBtn, startBtn);
      applyBtn.addEventListener('click', function () { openApplyNowModal(); });
    }

    // Header daily target counter
    document.querySelectorAll('header span').forEach(function (el) {
      if (el.textContent && el.textContent.includes('Daily target:')) {
        const extraStr = daily.extraApplied > 0 ? ` · +${daily.extraApplied} extra` : '';
        el.textContent = `Daily target: ${daily.scheduledApplied} / ${sched.maxDailyTarget}${extraStr}`;
      }
      if (el.textContent && el.textContent.includes('records synced')) {
        const total = appState.applications.length;
        el.textContent = `${total} record${total === 1 ? '' : 's'} synced`;
      }
    });

    // Sidebar scheduler dot, label, portals count
    const dot = document.querySelector('#app-sidebar [data-component-id="badge-dot"]');
    if (dot) {
      dot.classList.remove('bg-light-outline', 'dark:bg-dark-outline', 'bg-light-success', 'dark:bg-dark-success');
      if (sched.enabled || connectedCount > 0) {
        dot.classList.add('bg-light-success', 'dark:bg-dark-success');
      } else {
        dot.classList.add('bg-light-outline', 'dark:bg-dark-outline');
      }
      const labelEl = dot.nextElementSibling;
      if (labelEl) {
        labelEl.textContent = sched.enabled ? 'Schedule active' : (connectedCount > 0 ? 'Ready to apply' : 'Scheduler idle');
      }
    }

    document.querySelectorAll('#app-sidebar span').forEach(function (el) {
      if (el.textContent && /^\d+ portals?$/.test(el.textContent.trim())) {
        el.textContent = `${connectedCount} connected`;
      }
    });

    // Sidebar unread notifications badge
    const notifBadge = document.querySelector('#app-sidebar [data-component-id="badge-numeric"]');
    if (notifBadge) {
      const unread = appState.unreadNotifications || 0;
      notifBadge.hidden = unread === 0;
      notifBadge.setAttribute('aria-label', `${unread} unread alerts`);
      const inner = notifBadge.querySelector('span');
      if (inner) inner.textContent = String(unread);
    }

    // Sidebar account / readiness snippet
    const accountLine = document.getElementById('sidebar-pref-status') || document.querySelector('#app-sidebar .min-w-0 p:last-child');
    if (accountLine) {
      const hasResume = (appState.resumes || []).length > 0;
      const hasPrefs = Boolean(appState.preferences?.saved);
      if (hasResume && hasPrefs) {
        accountLine.textContent = `Resume ready · prefs saved`;
      } else if (hasPrefs) {
        const skillCnt = String(appState.preferences?.skills || '').split(',').map(function (s) { return s.trim(); }).filter(Boolean).length;
        accountLine.textContent = skillCnt > 0 ? `Prefs saved (${skillCnt} skills)` : 'Prefs saved · upload resume';
      } else if (hasResume) {
        accountLine.textContent = 'Resume ready · set prefs';
      } else if (connectedCount > 0) {
        accountLine.textContent = `${connectedCount} portal${connectedCount === 1 ? '' : 's'} connected`;
      } else {
        accountLine.textContent = 'Preferences not set';
      }
    }
  }

  // --- Page Renderers ---

  function renderCurrentPage() {
    if (!appState) return;
    if (PATH === '/job-portals') renderJobPortalsPage();
    else if (PATH === '/application-automation') renderAutomationPage();
    else if (PATH === '/job-discovery') renderDiscoveryPage();
    else if (PATH === '/job-preferences') renderPreferencesPage();
    else if (PATH === '/dashboard' || PATH === '/') renderDashboardPage();
    else if (PATH === '/application-tracker') renderTrackerPage();
    else if (PATH === '/resume-manager') renderResumePage();
    else if (PATH === '/excel-reports') renderExcelReportsPage();
    else if (PATH === '/notifications') renderNotificationsPage();
  }

  function renderPreferencesPage() {
    const p = appState.preferences || {};
    const setVal = function (id, val) {
      const el = document.getElementById(id);
      if (el && val !== undefined && val !== null) el.value = String(val);
    };
    const setChecked = function (id, checked) {
      const el = document.getElementById(id);
      if (el) el.checked = Boolean(checked);
    };

    const selectedRoles = Array.isArray(p.selectedRoles) ? p.selectedRoles : [];
    document.querySelectorAll('.role-cb').forEach(function (cb) {
      cb.checked = selectedRoles.includes(cb.value);
    });
    const roleCountEl = document.getElementById('roles-selected-count');
    if (roleCountEl) {
      const cnt = document.querySelectorAll('.role-cb:checked').length;
      roleCountEl.textContent = `${cnt} ${cnt === 1 ? 'role' : 'roles'} selected`;
    }

    setVal('custom-roles-input', p.customRoles || '');
    setVal('custom-skills-input', p.skills || '');
    setVal('custom-keywords-input', p.keywords || '');
    setVal('salary-currency', p.salaryCurrency || 'INR');
    setVal('salary-period', p.salaryPeriod || 'annual');
    setVal('salary-min', p.salaryMin || '');
    setVal('salary-max', p.salaryMax || '');
    setChecked('allow-undisclosed-salary', p.allowUndisclosedSalary !== false);

    const jobTypes = Array.isArray(p.jobTypes) ? p.jobTypes : ['Full-time', 'Internship'];
    document.querySelectorAll('.emp-cb').forEach(function (cb) {
      cb.checked = jobTypes.includes(cb.value);
    });
    const workModes = Array.isArray(p.workModes) ? p.workModes : ['Remote', 'Hybrid', 'On-site'];
    document.querySelectorAll('.workmode-cb').forEach(function (cb) {
      cb.checked = workModes.includes(cb.value);
    });
    const expLevels = Array.isArray(p.experienceLevels) ? p.experienceLevels : [];
    document.querySelectorAll('.exp-cb').forEach(function (cb) {
      cb.checked = expLevels.includes(cb.value);
    });

    setVal('job-duration', p.duration || 'any');
    setVal('custom-duration-input', p.customDuration || '');
    setVal('pref-country', p.country || '');
    setVal('pref-state', p.state || '');
    setVal('pref-city', p.cities || p.locations || '');
    setChecked('remote-only', Boolean(p.remoteOnly));
    setChecked('remote-worldwide', Boolean(p.remoteWorldwide));
    setChecked('include-internships', Boolean(p.includeInternships));
    setChecked('include-fresher', Boolean(p.includeFresher));
    setVal('exclude-companies', p.excludeCompanies || '');
    setVal('exclude-industries', p.excludeIndustries || '');
    setVal('exclude-keywords', p.excludeKeywords || '');
    setChecked('exclude-previously-applied', p.excludePreviouslyApplied !== false);
  }

  function renderJobPortalsPage() {
    const cards = document.querySelectorAll('section[aria-label="Supported job portals"] article');
    cards.forEach(function (card) {
      const connectBtn = card.querySelector('.connect-portal-btn');
      const cb = card.querySelector('.portal-mod-cb');
      if (!connectBtn) return;
      const portalName = connectBtn.getAttribute('data-portal');
      const portal = getPortalByNameOrSlug(portalName);
      if (!portal) return;

      if (cb) cb.checked = portal.selected;

      // Top status badge inside card — exact 6-state auth status for Naukri
      const statusBadge = card.querySelector('div.flex.items-start > span');
      const intStatus = portal.slug === 'naukri'
        ? (portal.authState || 'Not Connected')
        : (portal.integrationStatus || (portal.connected ? 'Connected' : (portal.mode === 'api' || portal.slug === 'direct-ats' ? 'Not connected' : 'Authentication required')));
      if (statusBadge) {
        statusBadge.className = `inline-flex items-center gap-gutter-xs px-gutter-sm py-gutter-xs rounded-sm font-label text-label-sm ${sourceBadgeClass(intStatus)}`;
        statusBadge.textContent = intStatus;
      }

      // Honest sync/status line
      let accountMeta = card.querySelector('.ja-portal-account-meta');
      if (!accountMeta) {
        accountMeta = document.createElement('p');
        accountMeta.className = 'ja-portal-account-meta font-mono text-[11px] break-words';
        const descBox = card.querySelector('div.flex.flex-col.gap-gutter-xs');
        if (descBox) descBox.appendChild(accountMeta);
      }
      if (portal.connected) {
        accountMeta.hidden = false;
        accountMeta.className = 'ja-portal-account-meta font-mono text-[11px] text-light-success dark:text-dark-success break-words';
        accountMeta.textContent = portal.lastSyncMessage || 'Verified & authenticated';
      } else if (portal.lastSyncMessage) {
        accountMeta.hidden = false;
        accountMeta.className = `ja-portal-account-meta font-mono text-[11px] break-words ${portal.automationBlocked || intStatus === 'Authentication Failed' ? 'text-light-error dark:text-dark-error' : 'text-light-on-surface-variant dark:text-dark-on-surface-variant'}`;
        accountMeta.textContent = portal.lastSyncMessage;
      } else {
        accountMeta.hidden = true;
      }

      // Action button text
      const footer = connectBtn.parentElement;
      const isApi = portal.mode === 'api' || portal.slug === 'direct-ats';
      if (portal.connected) {
        connectBtn.textContent = 'Manage / Re-verify';
        let quickApply = footer.querySelector('.ja-portal-apply-now');
        if (!quickApply) {
          quickApply = document.createElement('button');
          quickApply.type = 'button';
          quickApply.className = 'ja-portal-apply-now h-8 px-gutter-sm rounded-sm bg-light-primary dark:bg-dark-primary text-light-on-primary dark:text-dark-on-primary hover:bg-light-primary-container dark:hover:bg-dark-primary-container font-label text-label-sm whitespace-nowrap';
          quickApply.setAttribute('data-portal', portal.name);
          quickApply.textContent = 'Prepare Jobs';
          footer.insertBefore(quickApply, connectBtn);
        }
      } else {
        connectBtn.textContent = isApi
          ? 'Verify Live API'
          : (portal.slug === 'naukri' ? 'Login / Re-verify' : (portal.slug === 'glassdoor' ? 'Details' : 'Guided Config'));
        const quickApply = footer.querySelector('.ja-portal-apply-now');
        if (quickApply) quickApply.remove();
      }
    });

    const badge = document.getElementById('portals-selected-badge');
    if (badge) {
      const liveCnt = appState.metrics?.liveConnectedSources ?? appState.connectedCount ?? 0;
      badge.textContent = `${liveCnt} live API source${liveCnt === 1 ? '' : 's'} · ${appState.connectedCount} portal${appState.connectedCount === 1 ? '' : 's'} verified`;
    }
  }

  function renderAutomationPage() {
    const apps = appState.applications;
    const m = appState.metrics || {};
    const verified = m.applicationsVerified ?? 0;
    const awaiting = m.applicationsAwaitingApproval ?? 0;
    const manual = m.applicationsManualAction ?? 0;
    const failed = m.applicationsFailed ?? 0;

    const kpis = document.querySelectorAll('section[aria-label="Automation outcome status"] article span.tabular-nums');
    if (kpis.length >= 5) {
      kpis[0].textContent = String(verified);
      kpis[1].textContent = String(awaiting);
      kpis[2].textContent = String(manual);
      kpis[3].textContent = String(failed);
      kpis[4].textContent = String(m.applicationsSubmitted ?? verified);
    }

    const sched = appState.scheduler;
    const daily = appState.dailyCounters;

    const agentBadge = document.getElementById('agent-state-badge');
    if (agentBadge) {
      const extraText = daily.extraApplied > 0 ? ` (+${daily.extraApplied} extra)` : '';
      agentBadge.textContent = `${sched.enabled ? 'Schedule Active' : (appState.connectedCount > 0 ? 'Agent Ready' : 'Agent Idle')} · ${daily.scheduledApplied} / ${sched.maxDailyTarget}${extraText}`;
    }

    // Add prominent Apply Now (Extra Jobs) button inside the pipeline header
    const runAgentBtn = document.getElementById('run-agent-btn');
    if (runAgentBtn && !document.getElementById('ja-pipeline-apply-now')) {
      const btn = document.createElement('button');
      btn.id = 'ja-pipeline-apply-now';
      btn.type = 'button';
      btn.className = 'inline-flex items-center gap-gutter-xs h-9 px-gutter-md rounded-sm bg-light-secondary dark:bg-dark-secondary text-light-on-secondary dark:text-dark-on-secondary hover:opacity-90 font-label text-label-md transition-colors duration-state-change';
      btn.innerHTML = '<span class="material-symbols-outlined text-body-lg" aria-hidden="true">bolt</span><span>Apply Now (Extra Jobs)</span>';
      runAgentBtn.parentElement.insertBefore(btn, runAgentBtn);
      btn.addEventListener('click', function () { openApplyNowModal(); });
    }

    // Update pre-flight readiness indicators
    const readinessRow = document.querySelector('section[aria-label="AI application agent pipeline"] > div:last-child');
    if (readinessRow) {
      const dotClass = function (ok) {
        return ok ? 'bg-light-success dark:bg-dark-success' : 'bg-light-outline dark:bg-dark-outline';
      };
      readinessRow.innerHTML = [
        '<span class="font-label text-label-sm text-light-on-surface-variant dark:text-dark-on-surface-variant">Pre-flight readiness:</span>',
        `<a href="/job-portals" class="inline-flex items-center gap-gutter-xs font-body text-body-sm text-light-on-surface dark:text-dark-on-surface hover:underline"><span class="w-2 h-2 rounded-full ${dotClass(appState.connectedCount > 0)}"></span>${appState.connectedCount} portal${appState.connectedCount === 1 ? '' : 's'} connected</a>`,
        `<a href="/resume-manager" class="inline-flex items-center gap-gutter-xs font-body text-body-sm text-light-on-surface dark:text-dark-on-surface hover:underline"><span class="w-2 h-2 rounded-full ${dotClass(appState.resumes.length > 0)}"></span>${appState.resumes.length} resume${appState.resumes.length === 1 ? '' : 's'} uploaded</a>`,
        `<a href="/job-preferences" class="inline-flex items-center gap-gutter-xs font-body text-body-sm text-light-on-surface dark:text-dark-on-surface hover:underline"><span class="w-2 h-2 rounded-full ${dotClass(appState.preferences.saved)}"></span>${appState.preferences.saved ? 'Preferences saved' : 'Preferences not saved'}</a>`,
        `<span class="inline-flex items-center gap-gutter-xs font-mono text-mono-sm text-light-secondary dark:text-dark-secondary ml-auto tabular-nums">${esc(sched.nextRunLabel)}</span>`,
      ].join('');
    }

    // Hydrate scheduler form fields
    const enEl = document.getElementById('scheduler-enabled');
    const stEl = document.getElementById('sched-start-time');
    const fqEl = document.getElementById('sched-frequency');
    const mxEl = document.getElementById('sched-max-target');
    const winEl = document.getElementById('sched-window');
    if (enEl) enEl.checked = Boolean(sched.enabled);
    if (stEl) stEl.value = sched.startTime || '09:00';
    if (fqEl) fqEl.value = sched.frequency || 'daily';
    if (mxEl) mxEl.value = String(sched.maxDailyTarget || 50);
    if (winEl) winEl.value = sched.window || '09:00 – 18:00';

    const saveSchedBtn = document.getElementById('save-scheduler-btn');
    if (saveSchedBtn && !document.getElementById('ja-scheduler-extra-btn')) {
      saveSchedBtn.parentElement.classList.add('gap-gutter-sm', 'flex-wrap');
      const extraBtn = document.createElement('button');
      extraBtn.id = 'ja-scheduler-extra-btn';
      extraBtn.type = 'button';
      extraBtn.className = 'inline-flex items-center gap-gutter-xs h-9 px-gutter-md rounded-sm border border-light-primary dark:border-dark-primary text-light-primary dark:text-dark-primary hover:bg-light-surface-variant dark:hover:bg-dark-surface-variant font-label text-label-md';
      extraBtn.innerHTML = '<span class="material-symbols-outlined text-body-lg" aria-hidden="true">bolt</span><span>Run Extra Batch Now</span>';
      saveSchedBtn.parentElement.insertBefore(extraBtn, saveSchedBtn);
      extraBtn.addEventListener('click', function () { openApplyNowModal(); });
    }

    // Populate execution queue table
    const queueSection = document.querySelector('section[aria-label="Automation execution queue"]');
    if (queueSection) {
      const countSpan = queueSection.querySelector('span.tabular-nums');
      if (countSpan) countSpan.textContent = `${apps.length} record${apps.length === 1 ? '' : 's'}`;
      const tbody = queueSection.querySelector('tbody');
      if (tbody) {
        if (apps.length === 0) {
          tbody.innerHTML = '<tr><td colspan="5" class="px-gutter-lg py-gutter-xl text-center font-body text-body-md text-light-on-surface-variant dark:text-dark-on-surface-variant">Automation queue is empty. Connect a portal (like Naukri) and click Apply Now (Extra Jobs) to start applying.</td></tr>';
        } else {
          tbody.innerHTML = apps.slice(0, 15).map(function (a) {
            const triggerLabel = a.trigger === 'apply_now' ? ' · Guided' : (a.trigger === 'guided_prepare' ? ' · Guided' : ' · Legacy');
            const approveAction = (a.status === 'Pending' || a.status === 'Awaiting Approval' || a.status === 'Prepared' || a.status === 'Ready to Apply')
              ? `<button type="button" data-approve-id="${esc(a.id)}" class="ml-gutter-sm h-7 px-gutter-sm rounded-sm bg-light-primary dark:bg-dark-primary text-light-on-primary dark:text-dark-on-primary font-label text-label-sm">Authorize</button>`
              : `<button type="button" data-open-app-detail="${esc(a.id)}" class="ml-gutter-sm font-label text-label-sm text-light-secondary hover:underline">Manage</button>`;
            const safeUrl = /^https?:\/\//i.test(String(a.url || '')) ? String(a.url) : '';
            const safeCompanyUrl = /^https?:\/\//i.test(String(a.companyUrl || '')) ? String(a.companyUrl) : '';
            const verifyLinks = [
              safeUrl ? `<a href="${esc(safeUrl)}" target="_blank" rel="noopener noreferrer" class="font-mono text-mono-sm text-light-secondary dark:text-dark-secondary hover:underline">Job page</a>` : '',
              safeCompanyUrl ? `<a href="${esc(safeCompanyUrl)}" target="_blank" rel="noopener noreferrer" class="font-mono text-mono-sm text-light-primary dark:text-dark-primary hover:underline">Company careers</a>` : '',
            ].filter(Boolean).join('<span class="text-light-outline-variant dark:text-dark-outline-variant">·</span>');
            return [
              '<tr class="hover:bg-light-surface-container-low dark:hover:bg-dark-surface-container">',
              `  <td class="px-gutter-lg py-gutter-md"><div class="font-label text-label-md text-light-on-surface dark:text-dark-on-surface">${esc(a.company)}</div><div class="font-body text-body-sm text-light-on-surface-variant dark:text-dark-on-surface-variant">${esc(a.role)}</div>${verifyLinks ? `<div class="flex flex-wrap items-center gap-gutter-xs mt-0.5">${verifyLinks}</div>` : ''}</td>`,
              `  <td class="px-gutter-lg py-gutter-md font-body text-body-md text-light-on-surface dark:text-dark-on-surface">${esc(a.platform)}</td>`,
              `  <td class="px-gutter-lg py-gutter-md font-mono text-mono-sm text-light-on-surface-variant dark:text-dark-on-surface-variant">${esc(a.resumeUsed)}</td>`,
              `  <td class="px-gutter-lg py-gutter-md font-mono text-mono-sm text-light-on-surface-variant dark:text-dark-on-surface-variant">${esc(a.workflowStep || '07 Sync DB & Excel')}${esc(triggerLabel)}</td>`,
              `  <td class="px-gutter-lg py-gutter-md"><span class="inline-flex items-center px-gutter-sm py-gutter-xs rounded-sm font-label text-label-sm ${statusBadgeClass(a.status)}">${esc(a.status)}</span>${approveAction}</td>`,
              '</tr>',
            ].join('');
          }).join('');
        }
      }
    }
  }

  function renderDiscoveryPage() {
    const jobs = appState.discoveredJobs || [];
    const summary = document.getElementById('discovery-summary');
    const tbody = document.getElementById('jobs-tbody');
    const paginationInfo = document.getElementById('jobs-pagination-info');
    if (!tbody) return;

    const search = (document.getElementById('job-search')?.value || '').trim().toLowerCase();
    const applyFilter = document.getElementById('apply-type-filter')?.value || 'all';
    const minScoreEl = document.getElementById('min-score-range');
    const minScoreValEl = document.getElementById('min-score-val');
    const minScore = Number(minScoreEl?.value || 0);
    if (minScoreValEl) minScoreValEl.textContent = String(minScore);

    // Inject Source Health strip + Add Employer ATS Board URL bar + Domain/WorkMode filters once
    if (summary && summary.parentElement && !document.getElementById('ja-disc-extra-bar')) {
      const domains = appState.domains || [];
      const bar = document.createElement('div');
      bar.id = 'ja-disc-extra-bar';
      bar.className = 'flex flex-col gap-gutter-xs mt-gutter-xs w-full';
      bar.innerHTML = [
        '<div id="ja-source-health-strip" class="flex flex-wrap items-center gap-1.5"></div>',
        '<div class="flex flex-wrap items-center gap-gutter-sm">',
        `  <select id="ja-disc-domain" class="h-8 px-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant font-body text-body-sm"><option value="all">All domains</option>${domains.map(function (d) { return `<option value="${esc(d.slug)}">${esc(d.name)}</option>`; }).join('')}</select>`,
        '  <select id="ja-disc-workmode" class="h-8 px-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant font-body text-body-sm"><option value="all">All work modes</option><option value="Remote">Remote</option><option value="Hybrid">Hybrid</option><option value="On-site">On-site</option></select>',
        '  <label class="inline-flex items-center gap-1.5 font-body text-body-sm text-light-on-surface dark:text-dark-on-surface cursor-pointer"><input id="ja-disc-live-only" type="checkbox" class="rounded-sm text-light-primary"><span>Live API only</span></label>',
        '  <label class="inline-flex items-center gap-1.5 font-body text-body-sm text-light-on-surface dark:text-dark-on-surface cursor-pointer"><input id="ja-disc-saved-only" type="checkbox" class="rounded-sm text-light-primary"><span>Saved only</span></label>',
        '  <div class="flex items-center gap-1 ml-auto">',
        '    <input id="ja-ats-board-url" type="url" placeholder="Add Greenhouse/Lever/Ashby board URL..." class="h-8 w-64 max-w-full px-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant font-mono text-[11px]">',
        '    <button type="button" id="ja-add-ats-btn" class="h-8 px-gutter-sm rounded-sm border border-light-secondary dark:border-dark-secondary text-light-secondary dark:text-dark-secondary font-label text-label-sm whitespace-nowrap">+ Add ATS</button>',
        '  </div>',
        '</div>',
      ].join('');
      summary.insertAdjacentElement('afterend', bar);
      bar.querySelector('#ja-disc-domain').addEventListener('change', function (e) {
        discoveryFilterState.domain = e.target.value;
        renderDiscoveryPage();
      });
      bar.querySelector('#ja-disc-workmode').addEventListener('change', function (e) {
        discoveryFilterState.workMode = e.target.value;
        renderDiscoveryPage();
      });
      bar.querySelector('#ja-disc-live-only').addEventListener('change', function (e) {
        discoveryFilterState.liveOnly = e.target.checked;
        renderDiscoveryPage();
      });
      bar.querySelector('#ja-disc-saved-only').addEventListener('change', function (e) {
        discoveryFilterState.savedOnly = e.target.checked;
        renderDiscoveryPage();
      });
    }

    // Update Source Health strip on every render (including explicit API error details)
    const strip = document.getElementById('ja-source-health-strip');
    if (strip) {
      const healthEntries = Object.values(appState.sourceHealth || {});
      if (healthEntries.length === 0) {
        strip.innerHTML = '<span class="font-mono text-[11px] text-light-on-surface-variant">Click <strong>Run Discovery Scan</strong> to fetch live postings from Remote OK, Himalayas, Arbeitnow, Jobicy, Greenhouse, Lever &amp; Ashby.</span>';
      } else {
        const errorEntries = healthEntries.filter(function (h) { return h && h.status === 'Error'; });
        const errorBanner = errorEntries.length > 0
          ? `<div class="w-full px-2.5 py-1.5 rounded-sm bg-light-error-container dark:bg-dark-error-container text-light-on-error-container dark:text-dark-on-error-container font-mono text-[11px]">API error: ${errorEntries.map(function (e) { return `${esc(e.name)}: ${esc(e.message || 'request failed')}`; }).join(' · ')}</div>`
          : '';
        strip.innerHTML = healthEntries.map(function (h) {
          const latency = h.latencyMs ? ` · ${h.latencyMs}ms` : '';
          return `<span title="${esc(h.message || '')}" class="inline-flex items-center gap-1 px-2 py-0.5 rounded-sm font-mono text-[11px] ${sourceBadgeClass(h.status)}">${esc(h.name)}: ${esc(h.count ?? 0)}${esc(latency)}</span>`;
        }).join('') + '<span class="font-mono text-[11px] text-light-on-surface-variant ml-1">LinkedIn/Naukri/Indeed require browser login</span>' + errorBanner;
      }
    }

    const appliedSet = new Set(appState.applications.map(function (a) {
      return `${a.company.toLowerCase()}::${a.role.toLowerCase()}`;
    }));

    const filtered = jobs.filter(function (j) {
      const matchesSearch = !search ||
        String(j.role || '').toLowerCase().includes(search) ||
        String(j.company || '').toLowerCase().includes(search) ||
        String(j.portal || '').toLowerCase().includes(search) ||
        String(j.location || '').toLowerCase().includes(search) ||
        String(j.description || '').toLowerCase().includes(search);
      const matchesType = applyFilter === 'all' || j.applyType === applyFilter;
      const matchesDomain = discoveryFilterState.domain === 'all' || j.domainSlug === discoveryFilterState.domain;
      const matchesWorkMode = !discoveryFilterState.workMode || discoveryFilterState.workMode === 'all' || j.workMode === discoveryFilterState.workMode;
      const matchesLive = !discoveryFilterState.liveOnly || Boolean(j.isLive);
      const matchesSaved = !discoveryFilterState.savedOnly || Boolean(j.saved);
      return matchesSearch && matchesType && matchesDomain && matchesWorkMode && matchesLive && matchesSaved && Number(j.score || 0) >= minScore;
    });

    if (summary) {
      const savedCnt = jobs.filter(function (j) { return j.saved; }).length;
      const liveCnt = jobs.filter(function (j) { return j.isLive; }).length;
      summary.textContent = `${jobs.length} discovered (${liveCnt} live) · ${filtered.length} matching · ${savedCnt} saved`;
    }
    if (paginationInfo) {
      paginationInfo.textContent = `Showing ${filtered.length === 0 ? 0 : 1}–${Math.min(50, filtered.length)} of ${filtered.length}`;
    }

    if (filtered.length === 0) {
      tbody.innerHTML = '<tr><td colspan="6" class="px-gutter-lg py-gutter-xl text-center font-body text-body-md text-light-on-surface-variant dark:text-dark-on-surface-variant">No jobs match current filters. Click <strong>Run Discovery Scan</strong> to fetch live postings, or lower the minimum score slider.</td></tr>';
      return;
    }

    tbody.innerHTML = filtered.slice(0, 50).map(function (j) {
      const isApplied = appliedSet.has(`${j.company.toLowerCase()}::${j.role.toLowerCase()}`);
      const saveBtn = `<button type="button" data-bookmark-job-id="${esc(j.id)}" title="${j.saved ? 'Remove bookmark' : 'Save job'}" class="h-8 w-8 inline-flex items-center justify-center rounded-sm border border-light-outline-variant dark:border-dark-outline-variant ${j.saved ? 'bg-light-warning-container dark:bg-dark-warning-container text-light-on-warning-container dark:text-dark-on-warning-container' : 'bg-light-surface dark:bg-dark-surface text-light-on-surface-variant'}"><span class="material-symbols-outlined text-body-lg" aria-hidden="true">${j.saved ? 'bookmark' : 'bookmark_border'}</span></button>`;
      const actionHtml = isApplied
        ? `<div class="inline-flex items-center gap-gutter-xs">${saveBtn}<a href="/application-tracker" class="inline-flex items-center px-gutter-sm py-gutter-xs rounded-sm bg-light-surface-variant dark:bg-dark-surface-variant text-light-primary dark:text-dark-primary font-label text-label-sm whitespace-nowrap">In Tracker</a></div>`
        : `<div class="inline-flex items-center gap-gutter-xs">${saveBtn}<button type="button" data-apply-job-id="${esc(j.id)}" class="h-8 px-gutter-md rounded-sm bg-light-primary dark:bg-dark-primary text-light-on-primary dark:text-dark-on-primary hover:bg-light-primary-container dark:hover:bg-dark-primary-container font-label text-label-sm whitespace-nowrap">Prepare Application</button></div>`;
      const safeUrl = safeExternalUrl(j.url);
      const safeCompanyUrl = safeExternalUrl(j.companyUrl);
      const verifyLinks = [
        safeUrl ? `<a href="${esc(safeUrl)}" target="_blank" rel="noopener noreferrer" class="font-mono text-[11px] text-light-secondary dark:text-dark-secondary hover:underline">Open Application ↗</a>` : '',
        safeCompanyUrl && safeCompanyUrl !== safeUrl ? `<a href="${esc(safeCompanyUrl)}" target="_blank" rel="noopener noreferrer" class="font-mono text-[11px] text-light-primary dark:text-dark-primary hover:underline">Careers ↗</a>` : '',
      ].filter(Boolean).join('<span class="text-light-outline-variant dark:text-dark-outline-variant">·</span>');
      const liveTag = j.isLive
        ? '<span class="px-1.5 py-0.5 rounded-sm bg-light-success-container text-light-on-success-container font-mono text-[10px]">LIVE</span>'
        : '<span class="px-1.5 py-0.5 rounded-sm bg-light-surface-container text-light-on-surface-variant font-mono text-[10px]">Legacy</span>';
      const rawDesc = String(j.description || '').replace(/\s+/g, ' ').trim();
      const descSnippet = rawDesc ? (rawDesc.length > 160 ? rawDesc.slice(0, 160) + '…' : rawDesc) : '';
      const metaBits = [
        j.experience && j.experience !== 'Not specified' ? `Exp: ${esc(j.experience)}` : '',
        j.salary && j.salary !== 'Not disclosed' ? `Salary: ${esc(j.salary)}` : '',
        j.postedAt ? `Posted: ${esc(String(j.postedAt).slice(0, 10))}` : '',
      ].filter(Boolean).join(' · ');
      const jdMatch = j.jdMatchScore != null
        ? `<div class="font-mono text-[11px] text-light-on-surface-variant dark:text-dark-on-surface-variant">JD ${esc(j.jdMatchScore)}%</div>`
        : '';
      return [
        '<tr class="hover:bg-light-surface-container-low dark:hover:bg-dark-surface-container align-top">',
        `  <td class="px-gutter-lg py-gutter-md font-mono text-mono-md text-light-secondary dark:text-dark-secondary tabular-nums">${esc(j.score)}${jdMatch}</td>`,
        `  <td class="px-gutter-lg py-gutter-md"><div class="flex flex-wrap items-center gap-1.5"><span class="font-label text-label-md text-light-on-surface dark:text-dark-on-surface">${esc(j.role)}</span>${liveTag}</div><div class="font-body text-body-sm text-light-on-surface-variant dark:text-dark-on-surface-variant">${esc(j.company)}${j.domainName ? ` · ${esc(j.domainName)}` : ''}${metaBits ? ` · ${metaBits}` : ''}</div>${descSnippet ? `<p class="font-body text-[12px] text-light-on-surface-variant/85 mt-0.5 max-w-xl">${esc(descSnippet)}</p>` : ''}${verifyLinks ? `<div class="flex flex-wrap items-center gap-gutter-xs mt-1">${verifyLinks}</div>` : ''}</td>`,
        `  <td class="px-gutter-lg py-gutter-md font-body text-body-sm text-light-on-surface dark:text-dark-on-surface">${esc(j.portal)}<div class="font-mono text-[11px] text-light-on-surface-variant">${esc(j.source || '')}</div></td>`,
        `  <td class="px-gutter-lg py-gutter-md font-body text-body-sm text-light-on-surface-variant dark:text-dark-on-surface-variant">${esc(j.location || 'Not specified')}<div class="font-mono text-[11px]">${esc(j.workMode || '')}</div></td>`,
        `  <td class="px-gutter-lg py-gutter-md font-label text-label-sm text-light-on-surface dark:text-dark-on-surface">${esc(j.applyType || 'Direct ATS')}</td>`,
        `  <td class="px-gutter-lg py-gutter-md text-right">${actionHtml}</td>`,
        '</tr>',
      ].join('');
    }).join('');
  }

  function renderDashboardPage() {
    const apps = appState.applications;
    const jobs = appState.discoveredJobs;
    const m = appState.metrics || {};
    const totalJobs = m.totalJobsDiscovered ?? jobs.length;
    const liveJobs = m.liveJobsDiscovered ?? jobs.filter(function (j) { return j.isLive; }).length;
    const relevant = m.relevantJobs ?? jobs.filter(function (j) { return Number(j.score) >= 60; }).length;
    const verified = m.applicationsVerified ?? 0;
    const awaiting = m.applicationsAwaitingApproval ?? 0;
    const manual = m.applicationsManualAction ?? 0;
    const failed = m.applicationsFailed ?? 0;
    const legacyUnverified = m.applicationsLegacyUnverified ?? 0;
    const interviews = m.interviewsReceived ?? 0;
    const shortlisted = m.jobsShortlisted ?? 0;

    const kpiCards = document.querySelectorAll('section[aria-label="Key metrics"] article');
    if (kpiCards.length >= 4) {
      kpiCards[0].querySelector('p').textContent = String(totalJobs);
      kpiCards[0].querySelector('div > span').textContent = `${liveJobs} live · ${relevant} match`;
      kpiCards[1].querySelector('p').textContent = String(verified);
      kpiCards[1].querySelector('div > span').textContent = legacyUnverified > 0 ? `${legacyUnverified} legacy unverified` : `+${appState.dailyCounters.totalToday} today`;
      kpiCards[2].querySelector('p').textContent = String(interviews);
      kpiCards[3].querySelector('p').textContent = String(awaiting + manual + failed);
      kpiCards[3].querySelector('div > span').textContent = `${awaiting} wait · ${manual} manual · ${failed} fail`;
    }

    // Platform distribution bars
    const distRows = document.querySelectorAll('article:has(a[href="/job-portals"]) > div.flex.flex-col.gap-gutter-md > div');
    const distLabels = ['Greenhouse', 'Lever & Ashby', 'Remote OK & Himalayas', 'Arbeitnow & Jobicy', 'Legacy Portals'];
    const total = apps.length || 0;
    const subText = document.querySelector('article:has(a[href="/job-portals"]) header p');
    if (subText) {
      subText.textContent = `${m.liveConnectedSources ?? appState.connectedCount} live source${(m.liveConnectedSources ?? appState.connectedCount) === 1 ? '' : 's'} · ${total} record${total === 1 ? '' : 's'}`;
    }
    distRows.forEach(function (row, idx) {
      const label = distLabels[idx];
      if (!label) return;
      const count = apps.filter(function (a) {
        if (label === 'Greenhouse') return a.platform === 'Greenhouse';
        if (label === 'Lever & Ashby') return a.platform === 'Lever' || a.platform === 'Ashby';
        if (label === 'Remote OK & Himalayas') return a.platform === 'Remote OK' || a.platform === 'Himalayas';
        if (label === 'Arbeitnow & Jobicy') return a.platform === 'Arbeitnow' || a.platform === 'Jobicy';
        return ['Naukri', 'LinkedIn', 'Indeed', 'Foundit', 'Internshala', 'Wellfound'].includes(a.platform);
      }).length;
      const pct = total ? Math.round((count / total) * 100) : 0;
      const valSpan = row.querySelector('span.tabular-nums');
      const bar = row.querySelector('div > div');
      if (valSpan) valSpan.textContent = `${count} (${pct}%)`;
      if (bar) bar.style.width = `${pct}%`;
    });

    // Dashboard: Inject Quick Actions, Pipeline Funnel & Follow-Up Reminders panel once
    const kpiSection = document.querySelector('section[aria-label="Key metrics"]');
    if (kpiSection) {
      let hub = document.getElementById('ja-dashboard-power-hub');
      if (!hub) {
        hub = document.createElement('section');
        hub.id = 'ja-dashboard-power-hub';
        hub.className = 'grid grid-cols-1 lg:grid-cols-12 gap-gutter-md';
        kpiSection.insertAdjacentElement('afterend', hub);
      }
      const starredApps = apps.filter(function (a) { return a.starred; });
      const dueApps = apps.filter(function (a) { return isFollowUpDue(a.followUpDate); });
      const savedJobsCnt = jobs.filter(function (j) { return j.saved; }).length;
      const base = Math.max(1, apps.length);

      const dueHtml = dueApps.length === 0
        ? '<p class="font-body text-body-sm text-light-on-surface-variant dark:text-dark-on-surface-variant">No overdue follow-ups. Set reminders inside <strong>Application Tracker</strong> to stay on top of replies.</p>'
        : dueApps.slice(0, 4).map(function (a) {
            return `<button type="button" data-open-app-detail="${esc(a.id)}" class="w-full text-left flex items-center justify-between gap-gutter-sm px-gutter-sm py-1.5 rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant hover:bg-light-surface-container"><span class="font-label text-label-sm truncate">${esc(a.company)} — ${esc(a.role)}</span><span class="font-mono text-[11px] text-light-primary shrink-0">${esc(a.followUpDate)}</span></button>`;
          }).join('');

      hub.innerHTML = [
        '<article class="lg:col-span-7 bg-light-surface-container-lowest dark:bg-dark-surface-container-low border border-light-outline-variant dark:border-dark-outline-variant rounded-md p-gutter-lg flex flex-col gap-gutter-md">',
        '  <header class="flex flex-wrap items-center justify-between gap-gutter-sm">',
        '    <h2 class="font-headline text-headline-sm text-light-on-surface dark:text-dark-on-surface">Live Pipeline Funnel</h2>',
        `    <span class="font-mono text-mono-sm text-light-on-surface-variant">${apps.length} total · ${shortlisted} shortlisted · ${starredApps.length} ★ · ${savedJobsCnt} saved</span>`,
        '  </header>',
        '  <div class="grid grid-cols-2 sm:grid-cols-5 gap-gutter-sm">',
        `    <div class="p-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant"><div class="font-label text-label-sm text-light-on-surface-variant">Awaiting</div><div class="font-headline text-headline-sm tabular-nums">${awaiting}</div><div class="font-mono text-[11px] text-light-secondary">${apps.length ? Math.round((awaiting / base) * 100) : 0}%</div></div>`,
        `    <div class="p-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant"><div class="font-label text-label-sm text-light-on-surface-variant">Manual Step</div><div class="font-headline text-headline-sm tabular-nums">${manual}</div><div class="font-mono text-[11px] text-light-secondary">${apps.length ? Math.round((manual / base) * 100) : 0}%</div></div>`,
        `    <div class="p-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant"><div class="font-label text-label-sm text-light-on-surface-variant">Verified</div><div class="font-headline text-headline-sm tabular-nums">${verified}</div><div class="font-mono text-[11px] text-light-success">${apps.length ? Math.round((verified / base) * 100) : 0}%</div></div>`,
        `    <div class="p-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant"><div class="font-label text-label-sm text-light-on-surface-variant">Interviews</div><div class="font-headline text-headline-sm tabular-nums">${interviews}</div><div class="font-mono text-[11px] text-light-success">${apps.length ? Math.round((interviews / base) * 100) : 0}%</div></div>`,
        `    <div class="p-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant"><div class="font-label text-label-sm text-light-on-surface-variant">Failed</div><div class="font-headline text-headline-sm tabular-nums">${failed}</div><div class="font-mono text-[11px] text-light-error">${apps.length ? Math.round((failed / base) * 100) : 0}%</div></div>`,
        '  </div>',
        `  ${legacyUnverified > 0 ? `<p class="font-mono text-[11px] text-light-on-surface-variant">Note: ${legacyUnverified} older record(s) carry legacy status "Applied" without confirmation evidence and are excluded from Verified count until confirmed.</p>` : ''}`,
        '  <div class="flex flex-wrap items-center gap-gutter-xs pt-gutter-xs border-t border-light-outline-variant dark:border-dark-outline-variant">',
        '    <a href="/job-discovery" class="h-8 px-gutter-md rounded-sm bg-light-primary dark:bg-dark-primary text-light-on-primary dark:text-dark-on-primary font-label text-label-sm inline-flex items-center gap-1"><span class="material-symbols-outlined text-body-md" aria-hidden="true">search</span><span>Find Live Jobs</span></a>',
        '    <a href="/application-tracker" class="h-8 px-gutter-md rounded-sm border border-light-outline-variant dark:border-dark-outline-variant bg-light-surface dark:bg-dark-surface font-label text-label-sm inline-flex items-center">Update Tracker</a>',
        '    <a href="/excel-reports" class="h-8 px-gutter-md rounded-sm border border-light-outline-variant dark:border-dark-outline-variant bg-light-surface dark:bg-dark-surface font-label text-label-sm inline-flex items-center">View Excel Sheet</a>',
        '    <button type="button" id="download-excel-btn" class="h-8 px-gutter-md rounded-sm border border-light-secondary dark:border-dark-secondary text-light-secondary dark:text-dark-secondary font-label text-label-sm inline-flex items-center">Download XLSX</button>',
        '  </div>',
        '</article>',
        '<article class="lg:col-span-5 bg-light-surface-container-lowest dark:bg-dark-surface-container-low border border-light-outline-variant dark:border-dark-outline-variant rounded-md p-gutter-lg flex flex-col gap-gutter-sm">',
        '  <header class="flex items-center justify-between gap-gutter-sm">',
        '    <h2 class="font-headline text-headline-sm text-light-on-surface dark:text-dark-on-surface">Follow-Up Reminders</h2>',
        `    <span class="px-2 py-0.5 rounded-sm font-mono text-mono-sm ${dueApps.length > 0 ? 'bg-light-warning-container text-light-on-warning-container' : 'bg-light-surface-container text-light-on-surface-variant'}">${dueApps.length} due</span>`,
        '  </header>',
        `  <div class="flex flex-col gap-gutter-xs">${dueHtml}</div>`,
        '</article>',
      ].join('');
    }

    // Recent applications table
    const tbody = document.getElementById('applications-tbody');
    const paginationInfo = document.getElementById('pagination-info');
    if (tbody) {
      const search = (document.getElementById('table-search')?.value || '').trim().toLowerCase();
      const sFilter = document.getElementById('status-filter')?.value || 'all';
      const pFilter = document.getElementById('platform-filter')?.value || 'all';
      const filtered = apps.filter(function (a) {
        const ms = !search || a.company.toLowerCase().includes(search) || a.role.toLowerCase().includes(search) || a.platform.toLowerCase().includes(search);
        const mst = sFilter === 'all' || a.status === sFilter;
        const mp = pFilter === 'all' || a.platform === pFilter;
        return ms && mst && mp;
      });
      if (filtered.length === 0) {
        tbody.innerHTML = '<tr><td colspan="5" class="px-gutter-lg py-gutter-xl text-center font-body text-body-md text-light-on-surface-variant dark:text-dark-on-surface-variant">No applications recorded yet. Connect Naukri or another portal and click Apply Now to begin.</td></tr>';
      } else {
        tbody.innerHTML = filtered.slice(0, 10).map(function (a) {
          return [
            '<tr class="hover:bg-light-surface-container-low dark:hover:bg-dark-surface-container">',
            `  <td class="px-gutter-lg py-gutter-md"><button type="button" data-open-app-detail="${esc(a.id)}" class="font-label text-label-lg text-light-on-surface dark:text-dark-on-surface hover:underline">${a.starred ? '★ ' : ''}${esc(a.company)}</button></td>`,
            `  <td class="px-gutter-lg py-gutter-md"><span class="font-body text-body-md text-light-on-surface dark:text-dark-on-surface">${esc(a.role)}</span></td>`,
            `  <td class="px-gutter-lg py-gutter-md"><span class="font-body text-body-md text-light-on-surface-variant dark:text-dark-on-surface-variant">${esc(a.platform)}</span></td>`,
            `  <td class="px-gutter-lg py-gutter-md"><span class="font-mono text-mono-sm text-light-on-surface-variant dark:text-dark-on-surface-variant tabular-nums">${esc(a.date)}</span></td>`,
            `  <td class="px-gutter-lg py-gutter-md"><span class="inline-flex items-center px-gutter-sm py-gutter-xs rounded-sm font-label text-label-sm ${statusBadgeClass(a.status)}">${esc(a.status)}</span></td>`,
            '</tr>',
          ].join('');
        }).join('');
      }
      if (paginationInfo) {
        paginationInfo.textContent = `Showing ${filtered.length === 0 ? 0 : 1}–${Math.min(10, filtered.length)} of ${filtered.length}`;
      }
    }
  }

  function renderTrackerPage() {
    const apps = appState.applications;
    const counts = {
      Applied: 0,
      'Under Review': 0,
      Shortlisted: 0,
      'Interview Scheduled': 0,
      'Offer Received': 0,
      Rejected: 0,
      Withdrawn: 0,
      Failed: 0,
    };
    apps.forEach(function (a) {
      if (a.status === 'Confirmation Verified' || a.status === 'Submitted') counts.Applied++;
      else if (a.status === 'Pending' || a.status === 'Awaiting Approval' || a.status === 'Manual Action Required' || a.status === 'Prepared') counts['Under Review']++;
      else if (counts[a.status] !== undefined) counts[a.status]++;
    });

    const summaryCards = document.querySelectorAll('section[aria-label="Application pipeline status counts"] > div');
    const orderedKeys = ['Applied', 'Under Review', 'Shortlisted', 'Interview Scheduled', 'Offer Received', 'Rejected', 'Withdrawn', 'Failed'];
    summaryCards.forEach(function (card, idx) {
      const num = card.querySelector('span.tabular-nums');
      if (num && orderedKeys[idx]) num.textContent = String(counts[orderedKeys[idx]]);
    });

    const tableSection = document.querySelector('section[aria-label="Application records"]');
    if (!tableSection) return;

    // Inject Tracker Search, Filter, Priority & Follow-Up bar once
    if (!document.getElementById('ja-tracker-filter-bar')) {
      const bar = document.createElement('div');
      bar.id = 'ja-tracker-filter-bar';
      bar.className = 'px-gutter-lg py-gutter-sm bg-light-surface-container-low dark:bg-dark-surface-container border-b border-light-outline-variant dark:border-dark-outline-variant flex flex-wrap items-center justify-between gap-gutter-sm';
      bar.innerHTML = [
        '<div class="flex flex-wrap items-center gap-gutter-sm flex-1 min-w-[220px]">',
        '  <input id="ja-tr-search" type="search" placeholder="Search company, role, portal, contact..." class="h-8 w-full max-w-xs px-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant font-body text-body-sm">',
        '  <select id="ja-tr-status" class="h-8 px-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant font-body text-body-sm">',
        '    <option value="all">All statuses</option>',
        WORKFLOW_STATUS_OPTIONS.map(function (st) { return `    <option value="${esc(st)}">${esc(st)}</option>`; }).join(''),
        '  </select>',
        '</div>',
        '<div class="flex flex-wrap items-center gap-gutter-md">',
        '  <label class="inline-flex items-center gap-1.5 font-body text-body-sm cursor-pointer"><input id="ja-tr-starred" type="checkbox" class="rounded-sm text-light-primary"><span>Priority ★</span></label>',
        '  <label class="inline-flex items-center gap-1.5 font-body text-body-sm cursor-pointer"><input id="ja-tr-due" type="checkbox" class="rounded-sm text-light-primary"><span>Follow-up due</span></label>',
        '</div>',
      ].join('');
      const tableWrap = tableSection.querySelector('.overflow-x-auto') || tableSection.querySelector('table');
      if (tableWrap) tableWrap.parentElement.insertBefore(bar, tableWrap);
      bar.querySelector('#ja-tr-search').addEventListener('input', function (e) { trackerFilterState.search = e.target.value; renderTrackerPage(); });
      bar.querySelector('#ja-tr-status').addEventListener('change', function (e) { trackerFilterState.status = e.target.value; renderTrackerPage(); });
      bar.querySelector('#ja-tr-starred').addEventListener('change', function (e) { trackerFilterState.starredOnly = e.target.checked; renderTrackerPage(); });
      bar.querySelector('#ja-tr-due').addEventListener('change', function (e) { trackerFilterState.dueOnly = e.target.checked; renderTrackerPage(); });
    }

    const q = trackerFilterState.search.trim().toLowerCase();
    const filtered = apps.filter(function (a) {
      if (trackerFilterState.status !== 'all' && a.status !== trackerFilterState.status) return false;
      if (trackerFilterState.starredOnly && !a.starred) return false;
      if (trackerFilterState.dueOnly && !isFollowUpDue(a.followUpDate)) return false;
      if (!q) return true;
      return [a.company, a.role, a.platform, a.location, a.contactName, a.note, a.resumeUsed, a.confirmationRef]
        .some(function (v) { return String(v || '').toLowerCase().includes(q); });
    });

    const tbody = tableSection.querySelector('tbody');
    const pagination = tableSection.querySelector('p.tabular-nums');
    if (pagination) pagination.textContent = `Showing ${filtered.length === 0 ? 0 : 1}–${filtered.length} of ${apps.length}`;
    if (!tbody) return;
    if (filtered.length === 0) {
      tbody.innerHTML = '<tr><td colspan="8" class="px-gutter-lg py-gutter-xl text-center font-body text-body-md text-light-on-surface-variant dark:text-dark-on-surface-variant">No applications match current filters.</td></tr>';
      return;
    }

    tbody.innerHTML = filtered.map(function (a, i) {
      const safeUrl = safeExternalUrl(a.url);
      const safeCompanyUrl = safeExternalUrl(a.companyUrl);
      const due = isFollowUpDue(a.followUpDate);
      const statusSel = `<select data-inline-status-id="${esc(a.id)}" class="h-7 px-1.5 rounded-sm font-label text-label-sm border border-light-outline-variant dark:border-dark-outline-variant ${statusBadgeClass(a.status)}">${WORKFLOW_STATUS_OPTIONS.map(function (s) { return `<option value="${esc(s)}"${a.status === s ? ' selected' : ''}>${esc(s)}</option>`; }).join('')}</select>`;
      const prepCnt = Array.isArray(a.prepChecklist) ? a.prepChecklist.length : 0;
      const metaChips = [
        a.confirmationRef ? `<span class="font-mono text-[11px] text-light-success">Ref: ${esc(a.confirmationRef)}</span>` : '',
        a.failureReason ? `<span class="font-mono text-[11px] text-light-error">${esc(a.failureReason)}</span>` : '',
        a.followUpDate ? `<span class="font-mono text-[11px] ${due ? 'text-light-error dark:text-dark-error' : 'text-light-on-surface-variant'}">Follow-up: ${esc(a.followUpDate)}</span>` : '',
        a.interviewDate ? `<span class="font-mono text-[11px] text-light-secondary">Interview: ${esc(a.interviewDate)}</span>` : '',
        prepCnt > 0 ? `<span class="font-mono text-[11px] text-light-success">Prep ${prepCnt}/${PREP_CHECKLIST_ITEMS.length}</span>` : '',
      ].filter(Boolean).join(' · ');

      return [
        '<tr class="hover:bg-light-surface-container-low dark:hover:bg-dark-surface-container">',
        `  <td class="px-gutter-md py-gutter-sm font-mono text-mono-sm tabular-nums whitespace-nowrap"><button type="button" data-toggle-star-id="${esc(a.id)}" title="Toggle priority" class="mr-1 ${a.starred ? 'text-light-primary' : 'text-light-outline-variant'}">${a.starred ? '★' : '☆'}</button>${i + 1}</td>`,
        `  <td class="px-gutter-md py-gutter-sm"><div class="font-label text-label-md text-light-on-surface dark:text-dark-on-surface">${esc(a.company)}</div>${safeCompanyUrl ? `<a href="${esc(safeCompanyUrl)}" target="_blank" rel="noopener noreferrer" title="${esc(safeCompanyUrl)}" class="font-mono text-mono-sm text-light-primary dark:text-dark-primary hover:underline whitespace-nowrap">Official careers ↗</a>` : ''}</td>`,
        `  <td class="px-gutter-md py-gutter-sm"><div class="font-body text-body-md text-light-on-surface dark:text-dark-on-surface">${esc(a.role)}</div>${metaChips ? `<div>${metaChips}</div>` : ''}</td>`,
        `  <td class="px-gutter-md py-gutter-sm"><div class="font-body text-body-sm">${esc(a.platform)}</div>${safeUrl ? `<a href="${esc(safeUrl)}" target="_blank" rel="noopener noreferrer" title="${esc(safeUrl)}" class="font-mono text-mono-sm text-light-secondary dark:text-dark-secondary hover:underline whitespace-nowrap">Open form ↗</a>` : ''}</td>`,
        `  <td class="px-gutter-md py-gutter-sm font-mono text-mono-sm tabular-nums">${esc(a.dateTime || a.date)}</td>`,
        `  <td class="px-gutter-md py-gutter-sm font-body text-body-sm">${esc(a.location)}</td>`,
        `  <td class="px-gutter-md py-gutter-sm"><div class="font-mono text-mono-sm">${esc(a.resumeUsed)}</div><button type="button" data-open-app-detail="${esc(a.id)}" class="font-label text-label-sm text-light-secondary dark:text-dark-secondary hover:underline mt-0.5">Review / Verify / Packet</button></td>`,
        `  <td class="px-gutter-md py-gutter-sm">${statusSel}</td>`,
        '</tr>',
      ].join('');
    }).join('');
  }

  function renderResumePage() {
    const main = document.querySelector('main');
    if (!main) return;

    const resumes = appState.resumes || [];
    const profile = appState.candidateProfile || {};
    const domains = appState.domains || [];
    const selectedDomain = appState.selectedDomain || 'full-stack';

    // Update header versions badge
    document.querySelectorAll('header span').forEach(function (el) {
      if (el.textContent && el.textContent.includes('versions stored')) {
        el.textContent = `${resumes.length} version${resumes.length === 1 ? '' : 's'} stored`;
      }
    });

    // Accept TXT/MD in addition to PDF/DOCX
    const fileInput = document.getElementById('resume-file-input');
    if (fileInput) {
      fileInput.setAttribute('accept', '.pdf,.docx,.txt,.md');
    }

    // Hydrate "Verified candidate profile" card
    const profileSection = document.querySelector('section[aria-label="Resume upload and candidate profile"]');
    if (profileSection) {
      const reviewCb = profileSection.querySelector('article:first-child input[type="checkbox"]');
      if (reviewCb) {
        reviewCb.checked = appState.requireResumeReview !== false;
        if (!reviewCb.dataset.jaBound) {
          reviewCb.dataset.jaBound = '1';
          reviewCb.addEventListener('change', async function () {
            try {
              const data = await api('/api/resumes/profile', {
                method: 'POST',
                body: JSON.stringify({
                  fullName: profile.fullName || '',
                  email: profile.email || '',
                  phone: profile.phone || '',
                  totalExperience: profile.totalExperience || '',
                  skills: profile.skills || [],
                  requireResumeReview: reviewCb.checked,
                }),
              });
              appState = data.state;
            } catch (err) {
              showToast(err.message);
            }
          });
        }
      }

      const profileCard = profileSection.querySelector('article:nth-child(2)');
      if (profileCard) {
        const statusEl = profileCard.querySelector('header > span');
        if (statusEl) {
          const hasData = Boolean(profile.fullName || profile.email || (profile.skills && profile.skills.length));
          statusEl.textContent = hasData ? `Extracted (${(profile.skills || []).length} skills)` : 'Not extracted';
          statusEl.className = hasData
            ? 'font-mono text-mono-sm text-light-success dark:text-dark-success'
            : 'font-mono text-mono-sm text-light-on-surface-variant dark:text-dark-on-surface-variant';
        }
        const inputs = profileCard.querySelectorAll('input');
        if (inputs.length >= 4) {
          if (!inputs[0].dataset.jaTouched) inputs[0].value = profile.fullName || '';
          if (!inputs[1].dataset.jaTouched) inputs[1].value = profile.email || '';
          if (!inputs[2].dataset.jaTouched) inputs[2].value = profile.totalExperience || '';
          if (!inputs[3].dataset.jaTouched) inputs[3].value = Array.isArray(profile.skills) ? profile.skills.join(', ') : (profile.skills || '');
          inputs.forEach(function (inp, idx) {
            if (!inp.dataset.jaBound) {
              inp.dataset.jaBound = '1';
              inp.id = `ja-prof-field-${idx}`;
              inp.addEventListener('input', function () { inp.dataset.jaTouched = '1'; });
            }
          });
        }
        if (!document.getElementById('ja-save-profile-row')) {
          const saveRow = document.createElement('div');
          saveRow.id = 'ja-save-profile-row';
          saveRow.className = 'flex flex-wrap items-center justify-between gap-gutter-sm pt-gutter-xs border-t border-light-outline-variant dark:border-dark-outline-variant';
          saveRow.innerHTML = [
            '<label class="flex items-center gap-gutter-sm flex-1 min-w-[180px]">',
            '  <span class="font-label text-label-sm text-light-on-surface-variant dark:text-dark-on-surface-variant whitespace-nowrap">Phone</span>',
            `  <input id="ja-prof-phone" type="text" value="${esc(profile.phone || '')}" placeholder="+91 98XXXXXX10" class="w-full px-gutter-sm py-1 rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant text-light-on-surface dark:text-dark-on-surface font-mono text-mono-sm focus:outline-none focus:ring-2 focus:ring-light-primary">`,
            '</label>',
            '<button type="button" id="ja-save-profile-btn" class="h-8 px-gutter-md rounded-sm border border-light-outline-variant dark:border-dark-outline-variant bg-light-surface dark:bg-dark-surface text-light-on-surface dark:text-dark-on-surface hover:bg-light-surface-container font-label text-label-sm">Save Profile</button>',
          ].join('');
          profileCard.appendChild(saveRow);
        } else {
          const phoneInp = document.getElementById('ja-prof-phone');
          if (phoneInp && !phoneInp.dataset.jaTouched) phoneInp.value = profile.phone || '';
        }
      }
    }

    // Hydrate the official "Resume versions & application record" table
    const versionsSection = document.querySelector('section[aria-label="Resume versions"]');
    const oldOptCard = document.getElementById('ja-domain-optimizer-card');
    if (oldOptCard) oldOptCard.remove();
    const oldLaunchCard = document.getElementById('ja-domain-resume-launcher');
    if (oldLaunchCard) oldLaunchCard.remove();
    if (versionsSection) {
      const tbody = versionsSection.querySelector('tbody');
      if (!tbody) return;
      if (resumes.length === 0) {
        tbody.innerHTML = '<tr><td colspan="5" class="px-gutter-lg py-gutter-xl text-center font-body text-body-md text-light-on-surface-variant dark:text-dark-on-surface-variant">No resumes uploaded yet. Upload a PDF, DOCX, or TXT resume above to extract your profile and score it for ATS compatibility.</td></tr>';
        return;
      }

      tbody.innerHTML = resumes.map(function (r) {
        const badge = r.approvalStatus === 'Pending Review'
          ? 'bg-light-warning-container dark:bg-dark-warning-container text-light-on-warning-container dark:text-dark-on-warning-container'
          : 'bg-light-success-container dark:bg-dark-success-container text-light-on-success-container dark:text-dark-on-success-container';
        const approveBtn = r.approvalStatus === 'Pending Review'
          ? `<button type="button" data-approve-resume-id="${esc(r.id)}" class="ml-gutter-xs h-6 px-gutter-sm rounded-sm bg-light-primary dark:bg-dark-primary text-light-on-primary dark:text-dark-on-primary font-label text-label-sm">Approve</button>`
          : '';
        const meta = [];
        if (r.atsScore != null) meta.push(`ATS ${r.atsScore}/100`);
        if (r.jdMatchScore != null) meta.push(`JD ${r.jdMatchScore}%`);
        if (r.domainName) meta.push(r.domainName);
        if (r.primary) meta.push('Active');

        return [
          '<tr class="hover:bg-light-surface-container-low dark:hover:bg-dark-surface-container">',
          `  <td class="px-gutter-lg py-gutter-md"><div class="font-mono text-mono-sm text-light-on-surface dark:text-dark-on-surface">${esc(r.name)}</div><div class="font-body text-body-sm text-light-on-surface-variant dark:text-dark-on-surface-variant">${esc(meta.join(' · '))}</div><div class="flex flex-wrap items-center gap-gutter-sm mt-1"><button type="button" data-view-pdf-id="${esc(r.id)}" class="font-label text-label-sm text-light-primary dark:text-dark-primary hover:underline">View PDF</button><a href="/api/resumes/${encodeURIComponent(r.id)}/download?format=pdf" class="font-label text-label-sm text-light-primary dark:text-dark-primary hover:underline">Download PDF</a><button type="button" data-preview-resume-id="${esc(r.id)}" class="font-label text-label-sm text-light-secondary dark:text-dark-secondary hover:underline">ATS Report</button><a href="/api/resumes/${encodeURIComponent(r.id)}/download?format=docx" class="font-label text-label-sm text-light-on-surface-variant dark:text-dark-on-surface-variant hover:underline">DOCX</a><a href="/api/resumes/${encodeURIComponent(r.id)}/download?format=txt" class="font-label text-label-sm text-light-on-surface-variant dark:text-dark-on-surface-variant hover:underline">TXT</a></div></td>`,
          `  <td class="px-gutter-lg py-gutter-md font-mono text-mono-sm text-light-on-surface-variant dark:text-dark-on-surface-variant">${esc(r.format || (r.name.split('.').pop() || 'PDF').toUpperCase())}</td>`,
          `  <td class="px-gutter-lg py-gutter-md font-body text-body-sm text-light-on-surface dark:text-dark-on-surface">${esc(r.targetRole || 'Base Resume')}</td>`,
          `  <td class="px-gutter-lg py-gutter-md"><span class="inline-flex items-center px-gutter-sm py-gutter-xs rounded-sm font-label text-label-sm ${badge}">${esc(r.approvalStatus || 'Approved')}</span>${approveBtn}</td>`,
          `  <td class="px-gutter-lg py-gutter-md text-right font-mono text-mono-sm tabular-nums text-light-on-surface dark:text-dark-on-surface">${esc(r.appsUsed || 0)}</td>`,
          '</tr>',
        ].join('');
      }).join('');
    }
  }

  // --- Excel Sheet Viewer & Reports Page (/excel-reports) ---

  function excelColLetter(idx) {
    let n = idx + 1;
    let out = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      out = String.fromCharCode(65 + rem) + out;
      n = Math.floor((n - 1) / 26);
    }
    return out;
  }

  function buildExcelSheetMarkup(preview, stateObj, compact) {
    const columns = preview.columns || [];
    const allRows = preview.rows || [];
    const query = String(stateObj.search || '').trim().toLowerCase();
    const statusFilter = String(stateObj.status || '').trim();

    const filteredRows = allRows.filter(function (r) {
      if (statusFilter && r.status !== statusFilter) return false;
      if (!query) return true;
      return [r.company, r.role, r.portal, r.location, r.resumeUsed, r.notes, r.status]
        .some(function (v) { return String(v || '').toLowerCase().includes(query); });
    });

    if (stateObj.activeSheet === 'summary') {
      const sum = preview.summary || { metrics: [], portalBreakdown: [], domainBreakdown: [] };
      const metricRows = (sum.metrics || []).map(function (m, i) {
        return `<tr class="${i % 2 === 1 ? 'bg-light-surface-container-low/60 dark:bg-dark-surface-container/60' : ''}"><td class="px-gutter-sm py-gutter-sm font-mono text-mono-sm text-light-on-surface-variant dark:text-dark-on-surface-variant border-r border-light-outline-variant dark:border-dark-outline-variant text-center w-10">${i + 2}</td><td class="px-gutter-md py-gutter-sm font-body text-body-sm text-light-on-surface dark:text-dark-on-surface border-r border-light-outline-variant dark:border-dark-outline-variant">${esc(m.metric)}</td><td class="px-gutter-md py-gutter-sm font-mono text-mono-sm tabular-nums text-light-on-surface dark:text-dark-on-surface">${esc(m.value)}</td></tr>`;
      }).join('');
      const portalRows = (sum.portalBreakdown || []).map(function (p) {
        return `<tr><td class="px-gutter-sm py-gutter-sm border-r border-light-outline-variant dark:border-dark-outline-variant text-center font-mono text-mono-sm text-light-on-surface-variant">•</td><td class="px-gutter-md py-gutter-sm font-body text-body-sm border-r border-light-outline-variant dark:border-dark-outline-variant">${esc(p.label)}</td><td class="px-gutter-md py-gutter-sm font-mono text-mono-sm tabular-nums">${esc(p.count)}</td></tr>`;
      }).join('');
      const domainRows = (sum.domainBreakdown || []).map(function (d) {
        return `<tr><td class="px-gutter-sm py-gutter-sm border-r border-light-outline-variant dark:border-dark-outline-variant text-center font-mono text-mono-sm text-light-on-surface-variant">•</td><td class="px-gutter-md py-gutter-sm font-body text-body-sm border-r border-light-outline-variant dark:border-dark-outline-variant">${esc(d.label)}</td><td class="px-gutter-md py-gutter-sm font-mono text-mono-sm tabular-nums">${esc(d.count)}</td></tr>`;
      }).join('');
      return [
        '<div class="overflow-x-auto">',
        '  <table class="w-full max-w-3xl text-left border-collapse border border-light-outline-variant dark:border-dark-outline-variant">',
        '    <thead>',
        '      <tr class="bg-light-surface-container dark:bg-dark-surface-container border-b border-light-outline-variant dark:border-dark-outline-variant text-center font-mono text-mono-sm text-light-on-surface-variant"><th class="w-10 border-r border-light-outline-variant dark:border-dark-outline-variant py-1">#</th><th class="border-r border-light-outline-variant dark:border-dark-outline-variant py-1">A</th><th class="py-1">B</th></tr>',
        '      <tr class="bg-[#006399] text-white"><th class="px-gutter-sm py-gutter-sm font-mono text-mono-sm border-r border-white/20 text-center">1</th><th class="px-gutter-md py-gutter-sm font-label text-label-sm border-r border-white/20">Metric</th><th class="px-gutter-md py-gutter-sm font-label text-label-sm">Value</th></tr>',
        '    </thead>',
        `    <tbody class="divide-y divide-light-outline-variant dark:divide-dark-outline-variant">${metricRows}`,
        '      <tr class="bg-[#9B2F00] text-white"><td class="px-gutter-sm py-gutter-xs text-center font-mono text-mono-sm">—</td><td class="px-gutter-md py-gutter-xs font-label text-label-sm">Job Portal Breakdown</td><td class="px-gutter-md py-gutter-xs font-label text-label-sm">Applications</td></tr>',
        portalRows || '<tr><td colspan="3" class="px-gutter-md py-gutter-sm font-body text-body-sm text-light-on-surface-variant">No applications yet</td></tr>',
        '      <tr class="bg-[#006399] text-white"><td class="px-gutter-sm py-gutter-xs text-center font-mono text-mono-sm">—</td><td class="px-gutter-md py-gutter-xs font-label text-label-sm">Domain Breakdown</td><td class="px-gutter-md py-gutter-xs font-label text-label-sm">Applications</td></tr>',
        domainRows || '<tr><td colspan="3" class="px-gutter-md py-gutter-sm font-body text-body-sm text-light-on-surface-variant">No applications yet</td></tr>',
        '    </tbody>',
        '  </table>',
        '</div>',
      ].join('');
    }

    if (stateObj.activeSheet === 'jobs') {
      const jCols = preview.jobsColumns || [];
      const jRows = (preview.jobsRows || []).filter(function (r) {
        if (!query) return true;
        return jCols.some(function (c) { return String(r[c.key] ?? '').toLowerCase().includes(query); });
      });
      const jLetters = '<tr class="bg-light-surface-container dark:bg-dark-surface-container border-b border-light-outline-variant dark:border-dark-outline-variant text-center font-mono text-[11px] text-light-on-surface-variant"><th class="px-2 py-1 border-r border-light-outline-variant">#</th>'
        + jCols.map(function (_c, i) { return `<th class="px-2 py-1 border-r border-light-outline-variant">${excelColLetter(i)}</th>`; }).join('') + '</tr>';
      const jHeaders = '<tr class="bg-[#006399] text-white whitespace-nowrap"><th class="px-2 py-gutter-sm font-mono text-mono-sm border-r border-white/20 text-center">1</th>'
        + jCols.map(function (c) { return `<th class="px-gutter-md py-gutter-sm font-label text-label-sm border-r border-white/20">${esc(c.header)}</th>`; }).join('') + '</tr>';
      const jBody = jRows.length === 0
        ? `<tr><td colspan="${jCols.length + 1}" class="px-gutter-lg py-gutter-xl text-center font-body text-body-md text-light-on-surface-variant">No discovered jobs match the current filter.</td></tr>`
        : jRows.map(function (r, idx) {
            const bgCls = idx % 2 === 1 ? 'bg-light-surface-container-low/60 dark:bg-dark-surface-container/60' : 'bg-light-surface-container-lowest dark:bg-dark-surface-container-low';
            return `<tr class="${bgCls} whitespace-nowrap"><td class="px-2 py-gutter-sm font-mono text-mono-sm text-light-on-surface-variant border-r border-light-outline-variant text-center">${idx + 2}</td>`
              + jCols.map(function (c) {
                const val = r[c.key];
                if (c.key === 'url') {
                  const u = safeExternalUrl(val);
                  return u ? `<td class="px-gutter-md py-gutter-sm border-r border-light-outline-variant"><a href="${esc(u)}" target="_blank" rel="noopener noreferrer" class="font-mono text-mono-sm text-light-secondary hover:underline">${esc(stateObj.showFullUrls ? u : (u.length > 40 ? u.slice(0, 40) + '…' : u))}</a></td>` : '<td class="px-gutter-md py-gutter-sm border-r border-light-outline-variant">—</td>';
                }
                return `<td class="px-gutter-md py-gutter-sm font-body text-body-sm border-r border-light-outline-variant">${esc(val)}</td>`;
              }).join('') + '</tr>';
          }).join('');
      return [
        `<div class="overflow-auto ${compact ? 'max-h-[480px]' : 'max-h-[72vh]'} border border-light-outline-variant dark:border-dark-outline-variant rounded-sm">`,
        '  <table class="w-full text-left border-collapse">',
        `    <thead class="sticky top-0 z-10">${jLetters}${jHeaders}</thead>`,
        `    <tbody class="divide-y divide-light-outline-variant dark:divide-dark-outline-variant">${jBody}</tbody>`,
        '  </table>',
        '</div>',
        `<p class="font-mono text-mono-sm text-light-on-surface-variant dark:text-dark-on-surface-variant">Showing ${jRows.length} discovered job${jRows.length === 1 ? '' : 's'} · ${jCols.length} columns</p>`,
      ].join('');
    }

    const colLettersRow = '<tr class="bg-light-surface-container dark:bg-dark-surface-container border-b border-light-outline-variant dark:border-dark-outline-variant text-center font-mono text-[11px] text-light-on-surface-variant">'
      + '<th class="px-2 py-1 border-r border-light-outline-variant dark:border-dark-outline-variant">#</th>'
      + columns.map(function (_c, i) { return `<th class="px-2 py-1 border-r border-light-outline-variant dark:border-dark-outline-variant">${excelColLetter(i)}</th>`; }).join('')
      + '</tr>';

    const headerCellsRow = '<tr class="bg-[#9B2F00] text-white whitespace-nowrap">'
      + '<th class="px-2 py-gutter-sm font-mono text-mono-sm border-r border-white/20 text-center">1</th>'
      + columns.map(function (c) { return `<th class="px-gutter-md py-gutter-sm font-label text-label-sm border-r border-white/20">${esc(c.header)}</th>`; }).join('')
      + '</tr>';

    const bodyRows = filteredRows.length === 0
      ? `<tr><td colspan="${columns.length + 1}" class="px-gutter-lg py-gutter-xl text-center font-body text-body-md text-light-on-surface-variant dark:text-dark-on-surface-variant">No rows match the current filter.</td></tr>`
      : filteredRows.map(function (r, idx) {
          const safeUrl = safeExternalUrl(r.jobUrl);
          const safeCompanyUrl = safeExternalUrl(r.companyUrl);
          const jobUrlText = stateObj.showFullUrls ? safeUrl : (safeUrl.length > 42 ? safeUrl.slice(0, 42) + '…' : safeUrl);
          const compUrlText = stateObj.showFullUrls ? safeCompanyUrl : (safeCompanyUrl.length > 36 ? safeCompanyUrl.slice(0, 36) + '…' : safeCompanyUrl);
          const urlCell = safeUrl
            ? `<a href="${esc(safeUrl)}" target="_blank" rel="noopener noreferrer" title="${esc(safeUrl)}" class="font-mono text-mono-sm text-light-secondary dark:text-dark-secondary hover:underline whitespace-nowrap">${esc(jobUrlText)}</a>`
            : '—';
          const compCell = safeCompanyUrl
            ? `<a href="${esc(safeCompanyUrl)}" target="_blank" rel="noopener noreferrer" title="${esc(safeCompanyUrl)}" class="font-mono text-mono-sm text-light-primary dark:text-dark-primary hover:underline whitespace-nowrap">${esc(compUrlText)}</a>`
            : '—';
          const bgCls = idx % 2 === 1 ? 'bg-light-surface-container-low/60 dark:bg-dark-surface-container/60' : 'bg-light-surface-container-lowest dark:bg-dark-surface-container-low';
          return [
            `<tr class="${bgCls} hover:bg-light-surface-variant/30 dark:hover:bg-dark-surface-variant/30 whitespace-nowrap">`,
            `  <td class="px-2 py-gutter-sm font-mono text-mono-sm text-light-on-surface-variant border-r border-light-outline-variant dark:border-dark-outline-variant text-center">${idx + 2}</td>`,
            `  <td class="px-gutter-md py-gutter-sm font-mono text-mono-sm tabular-nums border-r border-light-outline-variant dark:border-dark-outline-variant">${esc(r.serialNo)}</td>`,
            `  <td class="px-gutter-md py-gutter-sm font-label text-label-sm border-r border-light-outline-variant dark:border-dark-outline-variant">${esc(r.company)}</td>`,
            `  <td class="px-gutter-md py-gutter-sm font-body text-body-sm border-r border-light-outline-variant dark:border-dark-outline-variant">${esc(r.role)}</td>`,
            `  <td class="px-gutter-md py-gutter-sm font-body text-body-sm border-r border-light-outline-variant dark:border-dark-outline-variant">${esc(r.portal)}</td>`,
            `  <td class="px-gutter-md py-gutter-sm font-mono text-mono-sm tabular-nums border-r border-light-outline-variant dark:border-dark-outline-variant">${esc(r.appDate)}</td>`,
            `  <td class="px-gutter-md py-gutter-sm font-mono text-mono-sm tabular-nums border-r border-light-outline-variant dark:border-dark-outline-variant">${esc(r.appTime)}</td>`,
            `  <td class="px-gutter-md py-gutter-sm font-mono text-mono-sm border-r border-light-outline-variant dark:border-dark-outline-variant">${esc(r.salary)}</td>`,
            `  <td class="px-gutter-md py-gutter-sm font-body text-body-sm border-r border-light-outline-variant dark:border-dark-outline-variant">${esc(r.location)}</td>`,
            `  <td class="px-gutter-md py-gutter-sm font-body text-body-sm border-r border-light-outline-variant dark:border-dark-outline-variant">${esc(r.workMode)}</td>`,
            `  <td class="px-gutter-md py-gutter-sm font-body text-body-sm border-r border-light-outline-variant dark:border-dark-outline-variant">${esc(r.employmentType)}</td>`,
            `  <td class="px-gutter-md py-gutter-sm font-body text-body-sm border-r border-light-outline-variant dark:border-dark-outline-variant">${esc(r.experience)}</td>`,
            `  <td class="px-gutter-md py-gutter-sm font-mono text-mono-sm border-r border-light-outline-variant dark:border-dark-outline-variant">${esc(r.score ?? '')}</td>`,
            `  <td class="px-gutter-md py-gutter-sm border-r border-light-outline-variant dark:border-dark-outline-variant">${urlCell}</td>`,
            `  <td class="px-gutter-md py-gutter-sm border-r border-light-outline-variant dark:border-dark-outline-variant">${compCell}</td>`,
            `  <td class="px-gutter-md py-gutter-sm border-r border-light-outline-variant dark:border-dark-outline-variant"><span class="inline-flex items-center px-2 py-0.5 rounded-sm font-label text-label-sm ${statusBadgeClass(r.status)}">${esc(r.status)}</span></td>`,
            `  <td class="px-gutter-md py-gutter-sm font-mono text-mono-sm border-r border-light-outline-variant dark:border-dark-outline-variant">${esc(r.confirmationRef || '')}</td>`,
            `  <td class="px-gutter-md py-gutter-sm font-mono text-mono-sm border-r border-light-outline-variant dark:border-dark-outline-variant">${esc(r.resumeUsed)}</td>`,
            `  <td class="px-gutter-md py-gutter-sm font-body text-body-sm text-light-on-surface-variant dark:text-dark-on-surface-variant">${esc(r.notes)}</td>`,
            '</tr>',
          ].join('');
        }).join('');

    return [
      `<div class="overflow-auto ${compact ? 'max-h-[480px]' : 'max-h-[72vh]'} border border-light-outline-variant dark:border-dark-outline-variant rounded-sm">`,
      '  <table class="w-full text-left border-collapse">',
      `    <thead class="sticky top-0 z-10">${colLettersRow}${headerCellsRow}</thead>`,
      `    <tbody class="divide-y divide-light-outline-variant dark:divide-dark-outline-variant">${bodyRows}</tbody>`,
      '  </table>',
      '</div>',
      `<p class="font-mono text-mono-sm text-light-on-surface-variant dark:text-dark-on-surface-variant">Showing ${filteredRows.length} of ${allRows.length} row${allRows.length === 1 ? '' : 's'} · ${columns.length} columns (A–${excelColLetter(columns.length - 1)})</p>`,
    ].join('');
  }

  function openExcelViewerModal() {
    let modal = document.getElementById('ja-excel-viewer-modal');
    if (!modal) {
      modal = document.createElement('div');
      modal.id = 'ja-excel-viewer-modal';
      modal.setAttribute('role', 'dialog');
      modal.setAttribute('aria-modal', 'true');
      modal.className = 'fixed inset-0 z-50 flex items-center justify-center p-gutter-md bg-light-on-surface/60 dark:bg-dark-surface-container-lowest/85';
      modal.innerHTML = [
        '<div class="w-full max-w-[96vw] max-h-[94vh] flex flex-col bg-light-surface-container-lowest dark:bg-dark-surface-container-low border border-light-outline-variant dark:border-dark-outline-variant rounded-md overflow-hidden">',
        '  <header class="flex flex-wrap items-center justify-between gap-gutter-sm px-gutter-lg py-gutter-md border-b border-light-outline-variant dark:border-dark-outline-variant">',
        '    <div class="flex items-center gap-gutter-sm">',
        '      <span class="material-symbols-outlined text-body-lg text-light-primary dark:text-dark-primary" aria-hidden="true">table_view</span>',
        '      <h2 class="font-headline text-headline-sm text-light-on-surface dark:text-dark-on-surface">AI_JobApply_Tracker.xlsx — Sheet Viewer</h2>',
        '    </div>',
        '    <div class="flex flex-wrap items-center gap-gutter-xs">',
        '      <button type="button" data-excel-sheet-tab="applications" class="h-8 px-gutter-md rounded-sm font-label text-label-sm border">Applications</button>',
        '      <button type="button" data-excel-sheet-tab="jobs" class="h-8 px-gutter-md rounded-sm font-label text-label-sm border">Discovered Jobs</button>',
        '      <button type="button" data-excel-sheet-tab="summary" class="h-8 px-gutter-md rounded-sm font-label text-label-sm border">Dashboard Summary</button>',
        '      <button type="button" id="ja-xv-dl-xlsx" class="h-8 px-gutter-md rounded-sm bg-light-primary dark:bg-dark-primary text-light-on-primary dark:text-dark-on-primary font-label text-label-sm">Download XLSX</button>',
        '      <button type="button" id="ja-xv-dl-csv" class="h-8 px-gutter-md rounded-sm border border-light-outline-variant dark:border-dark-outline-variant font-label text-label-sm">CSV</button>',
        '      <button type="button" id="ja-xv-close" aria-label="Close Excel viewer" class="w-8 h-8 inline-flex items-center justify-center rounded-sm hover:bg-light-surface-container dark:hover:bg-dark-surface-container"><span class="material-symbols-outlined text-body-lg" aria-hidden="true">close</span></button>',
        '    </div>',
        '  </header>',
        '  <div id="ja-xv-body" class="p-gutter-md flex flex-col gap-gutter-sm overflow-auto"></div>',
        '</div>',
      ].join('\n');
      document.body.appendChild(modal);
      modal.querySelector('#ja-xv-close').addEventListener('click', function () { modal.hidden = true; });
      modal.addEventListener('click', function (e) { if (e.target === modal) modal.hidden = true; });
      modal.querySelector('#ja-xv-dl-xlsx').addEventListener('click', downloadExcelReport);
      modal.querySelector('#ja-xv-dl-csv').addEventListener('click', downloadCsvReport);
    }
    modal.hidden = false;
    refreshExcelViewerPanels();
  }

  function refreshExcelViewerPanels() {
    const preview = excelViewerState.previewData;
    if (!preview) return;
    document.querySelectorAll('[data-excel-sheet-tab]').forEach(function (btn) {
      const isActive = btn.getAttribute('data-excel-sheet-tab') === excelViewerState.activeSheet;
      btn.className = isActive
        ? 'h-8 px-gutter-md rounded-sm font-label text-label-sm border border-light-primary dark:border-dark-primary bg-light-surface-variant dark:bg-dark-surface-variant text-light-primary dark:text-dark-primary'
        : 'h-8 px-gutter-md rounded-sm font-label text-label-sm border border-light-outline-variant dark:border-dark-outline-variant bg-light-surface dark:bg-dark-surface text-light-on-surface dark:text-dark-on-surface';
    });
    const inlineHost = document.getElementById('ja-excel-viewer-body');
    if (inlineHost) {
      inlineHost.innerHTML = buildExcelSheetMarkup(preview, excelViewerState, true);
    }
    const modalHost = document.getElementById('ja-xv-body');
    if (modalHost) {
      modalHost.innerHTML = buildExcelSheetMarkup(preview, excelViewerState, false);
    }
  }

  async function renderExcelReportsPage() {
    const apps = appState.applications || [];
    const includeSummary = getIncludeSummaryFlag();

    // Clean filename label in header (remove old year suffix)
    document.querySelectorAll('header span').forEach(function (el) {
      if (el.textContent && el.textContent.trim() === 'AI_JobApply_Tracker_2026.xlsx') {
        el.textContent = 'AI_JobApply_Tracker.xlsx';
      }
    });

    // Inject View Sheet & Download CSV buttons right next to Download Excel
    const dlBtn = document.getElementById('download-excel-btn');
    if (dlBtn && dlBtn.parentElement && !document.getElementById('view-excel-btn')) {
      const viewBtn = document.createElement('button');
      viewBtn.id = 'view-excel-btn';
      viewBtn.type = 'button';
      viewBtn.className = 'inline-flex items-center justify-center gap-gutter-xs h-9 px-gutter-md rounded-sm border border-light-secondary dark:border-dark-secondary bg-light-surface dark:bg-dark-surface text-light-secondary dark:text-dark-secondary hover:bg-light-surface-container-low dark:hover:bg-dark-surface-container font-label text-label-lg shrink-0';
      viewBtn.innerHTML = '<span class="material-symbols-outlined text-body-lg" aria-hidden="true">visibility</span><span class="whitespace-nowrap">View Sheet</span>';
      dlBtn.parentElement.insertBefore(viewBtn, dlBtn);

      const csvBtn = document.createElement('button');
      csvBtn.id = 'download-csv-btn';
      csvBtn.type = 'button';
      csvBtn.className = 'inline-flex items-center justify-center gap-gutter-xs h-9 px-gutter-md rounded-sm border border-light-outline-variant dark:border-dark-outline-variant bg-light-surface dark:bg-dark-surface text-light-on-surface dark:text-dark-on-surface hover:bg-light-surface-container-low dark:hover:bg-dark-surface-container font-label text-label-md shrink-0';
      csvBtn.innerHTML = '<span class="whitespace-nowrap">CSV</span>';
      dlBtn.insertAdjacentElement('afterend', csvBtn);
    }

    // Update the 4 summary stat tiles
    const statValues = document.querySelectorAll('section[aria-label="Excel workbook configuration"] .grid p.tabular-nums');
    if (statValues.length >= 4) {
      statValues[0].textContent = String(apps.length);
      statValues[1].textContent = includeSummary ? '3' : '2';
      statValues[2].textContent = String(appState.duplicatesBlocked || 0);
      statValues[3].textContent = String(appState.backupsCount || 0);
    }

    // Bind Force Sync once
    const syncBtn = document.getElementById('sync-workbook-btn');
    if (syncBtn && !syncBtn.dataset.jaBound) {
      syncBtn.dataset.jaBound = '1';
      syncBtn.addEventListener('click', function (e) {
        e.stopImmediatePropagation();
        fetchState().then(function () {
          showToast(`Excel workbook synced with ${appState.applications.length} live record(s).`);
        }).catch(function () {});
      }, true);
    }

    // Upgrade preview section into an interactive two-tab Excel Sheet Viewer
    const previewSection = document.querySelector('section[aria-label="Excel 15-column schema preview"]');
    if (!previewSection) return;

    if (!document.getElementById('ja-excel-viewer-body')) {
      previewSection.innerHTML = [
        '<div class="px-gutter-lg py-gutter-md border-b border-light-outline-variant dark:border-dark-outline-variant flex flex-wrap items-center justify-between gap-gutter-sm">',
        '  <div>',
        '    <h2 class="font-headline text-headline-sm text-light-on-surface dark:text-dark-on-surface">Excel Sheet Viewer — AI_JobApply_Tracker.xlsx</h2>',
        '    <p class="font-body text-body-sm text-light-on-surface-variant dark:text-dark-on-surface-variant">Inspect every row, clickable Job URL, Company Careers URL, and Dashboard Summary before downloading</p>',
        '  </div>',
        '  <div class="flex flex-wrap items-center gap-gutter-xs">',
        '    <button type="button" data-excel-sheet-tab="applications" class="h-8 px-gutter-md rounded-sm font-label text-label-sm border">Applications</button>',
        '    <button type="button" data-excel-sheet-tab="jobs" class="h-8 px-gutter-md rounded-sm font-label text-label-sm border">Discovered Jobs</button>',
        '    <button type="button" data-excel-sheet-tab="summary" class="h-8 px-gutter-md rounded-sm font-label text-label-sm border">Dashboard Summary</button>',
        '    <button type="button" id="ja-inline-expand-excel" class="h-8 px-gutter-md rounded-sm border border-light-outline-variant dark:border-dark-outline-variant bg-light-surface dark:bg-dark-surface text-light-on-surface dark:text-dark-on-surface font-label text-label-sm inline-flex items-center gap-1"><span class="material-symbols-outlined text-body-md" aria-hidden="true">open_in_full</span><span>Full Screen</span></button>',
        '  </div>',
        '</div>',
        '<div class="px-gutter-lg py-gutter-sm bg-light-surface-container-low dark:bg-dark-surface-container border-b border-light-outline-variant dark:border-dark-outline-variant flex flex-wrap items-center justify-between gap-gutter-sm">',
        '  <div class="flex flex-wrap items-center gap-gutter-sm flex-1 min-w-[220px]">',
        '    <input id="ja-xv-search" type="search" placeholder="Search company, role, portal, resume..." class="h-8 w-full max-w-xs px-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant font-body text-body-sm text-light-on-surface dark:text-dark-on-surface">',
        '    <select id="ja-xv-status" class="h-8 px-gutter-sm rounded-sm bg-light-surface dark:bg-dark-surface border border-light-outline-variant dark:border-dark-outline-variant font-body text-body-sm text-light-on-surface dark:text-dark-on-surface">',
        '      <option value="">All statuses</option>',
        WORKFLOW_STATUS_OPTIONS.map(function (st) { return `      <option value="${esc(st)}">${esc(st)}</option>`; }).join(''),
        '    </select>',
        '  </div>',
        '  <label class="inline-flex items-center gap-gutter-xs font-body text-body-sm text-light-on-surface dark:text-dark-on-surface cursor-pointer">',
        '    <input id="ja-xv-full-urls" type="checkbox" class="rounded-sm border-light-outline dark:border-dark-outline text-light-primary">',
        '    <span>Show full URLs</span>',
        '  </label>',
        '</div>',
        '<div id="ja-excel-viewer-body" class="p-gutter-md flex flex-col gap-gutter-xs"></div>',
      ].join('\n');

      const searchEl = document.getElementById('ja-xv-search');
      const statusEl = document.getElementById('ja-xv-status');
      const fullUrlEl = document.getElementById('ja-xv-full-urls');
      if (searchEl) searchEl.addEventListener('input', function () { excelViewerState.search = searchEl.value; refreshExcelViewerPanels(); });
      if (statusEl) statusEl.addEventListener('change', function () { excelViewerState.status = statusEl.value; refreshExcelViewerPanels(); });
      if (fullUrlEl) fullUrlEl.addEventListener('change', function () { excelViewerState.showFullUrls = fullUrlEl.checked; refreshExcelViewerPanels(); });
    }

    try {
      excelViewerState.previewData = await api('/api/reports/preview', { method: 'GET' });
      refreshExcelViewerPanels();
    } catch (err) {
      const inlineHost = document.getElementById('ja-excel-viewer-body');
      if (inlineHost) {
        inlineHost.innerHTML = `<p class="font-body text-body-sm text-light-error dark:text-dark-error">${esc(err.message || 'Could not load Excel preview.')}</p>`;
      }
    }
  }

  function renderNotificationsPage() {
    const main = document.querySelector('main');
    if (!main) return;
    let feed = document.getElementById('ja-notifications-feed');
    if (!feed) {
      feed = document.createElement('section');
      feed.id = 'ja-notifications-feed';
      feed.className = 'bg-light-surface-container-lowest dark:bg-dark-surface-container-low border border-light-outline-variant dark:border-dark-outline-variant rounded-md p-gutter-lg flex flex-col gap-gutter-sm';
      main.prepend(feed);
    }
    const items = appState.notifications || [];
    if (items.length === 0) {
      feed.innerHTML = '<h2 class="font-headline text-headline-sm text-light-on-surface dark:text-dark-on-surface">Activity alerts</h2><p class="font-body text-body-sm text-light-on-surface-variant dark:text-dark-on-surface-variant">No alerts yet. Connect a portal or run Apply Now to see live updates.</p>';
      return;
    }
    feed.innerHTML = '<div class="flex items-center justify-between"><h2 class="font-headline text-headline-sm text-light-on-surface dark:text-dark-on-surface">Live activity alerts</h2><button type="button" id="ja-mark-all-read" class="font-label text-label-sm text-light-secondary dark:text-dark-secondary hover:underline">Mark all read</button></div>' +
      items.slice(0, 20).map(function (n) {
        return `<div class="p-gutter-md rounded-sm border border-light-outline-variant dark:border-dark-outline-variant bg-light-surface-container-low dark:bg-dark-surface-container flex items-start justify-between gap-gutter-md"><div><div class="font-label text-label-md text-light-on-surface dark:text-dark-on-surface">${esc(n.title)}</div><div class="font-body text-body-sm text-light-on-surface-variant dark:text-dark-on-surface-variant">${esc(n.message)}</div></div><span class="font-mono text-mono-sm text-light-on-surface-variant dark:text-dark-on-surface-variant whitespace-nowrap">${esc(n.label)}</span></div>`;
      }).join('');
  }

  // --- Capture-phase Event Delegation (overrides static toast stubs cleanly) ---

  document.addEventListener('click', async function (e) {
    // 1. Connect Account / Manage Portal buttons on /job-portals
    const connectBtn = e.target.closest('.connect-portal-btn');
    if (connectBtn) {
      e.preventDefault();
      e.stopImmediatePropagation();
      openPortalModal(connectBtn.getAttribute('data-portal'));
      return;
    }

    // 2. Per-portal Apply Now button on /job-portals
    const portalApplyBtn = e.target.closest('.ja-portal-apply-now');
    if (portalApplyBtn) {
      e.preventDefault();
      e.stopImmediatePropagation();
      openApplyNowModal(portalApplyBtn.getAttribute('data-portal'));
      return;
    }

    // 3. Header Start Auto-Apply button
    const startBtn = e.target.closest('#start-automation-btn');
    if (startBtn) {
      e.preventDefault();
      e.stopImmediatePropagation();
      openApplyNowModal();
      return;
    }

    // 4. Download Excel / View Excel Sheet / Download CSV buttons
    const dlBtn = e.target.closest('#download-excel-btn');
    if (dlBtn) {
      e.preventDefault();
      e.stopImmediatePropagation();
      void downloadExcelReport();
      return;
    }
    const csvBtn = e.target.closest('#download-csv-btn');
    if (csvBtn) {
      e.preventDefault();
      e.stopImmediatePropagation();
      void downloadCsvReport();
      return;
    }
    if (e.target.closest('#view-excel-btn') || e.target.closest('#ja-inline-expand-excel')) {
      e.preventDefault();
      e.stopImmediatePropagation();
      openExcelViewerModal();
      return;
    }
    const sheetTabBtn = e.target.closest('[data-excel-sheet-tab]');
    if (sheetTabBtn) {
      e.preventDefault();
      excelViewerState.activeSheet = sheetTabBtn.getAttribute('data-excel-sheet-tab') || 'applications';
      refreshExcelViewerPanels();
      return;
    }

    // 5. Run AI Agent button on /application-automation
    const runAgentBtn = e.target.closest('#run-agent-btn');
    if (runAgentBtn) {
      e.preventDefault();
      e.stopImmediatePropagation();
      openApplyNowModal();
      return;
    }

    // 6. Save Schedule button on /application-automation
    const saveSchedBtn = e.target.closest('#save-scheduler-btn');
    if (saveSchedBtn) {
      e.preventDefault();
      e.stopImmediatePropagation();
      const dayLabels = Array.from(document.querySelectorAll('section[aria-label="Agent rules and scheduler"] input[type="checkbox"]:checked'))
        .map(function (el) { return el.nextElementSibling?.textContent?.trim(); })
        .filter(function (d) { return ['Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun'].includes(d); });
      try {
        const data = await api('/api/scheduler', {
          method: 'POST',
          body: JSON.stringify({
            enabled: Boolean(document.getElementById('scheduler-enabled')?.checked),
            startTime: document.getElementById('sched-start-time')?.value || '09:00',
            frequency: document.getElementById('sched-frequency')?.value || 'daily',
            maxDailyTarget: Number(document.getElementById('sched-max-target')?.value) || 50,
            window: document.getElementById('sched-window')?.value || '09:00 – 18:00',
            activeDays: dayLabels,
          }),
        });
        appState = data.state;
        renderGlobalChrome();
        renderCurrentPage();
        showToast(`Schedule saved: ${data.scheduler.nextRunLabel}. You can still use Apply Now anytime for extra jobs.`);
      } catch (err) {
        showToast(err.message);
      }
      return;
    }

    // 7. Run Discovery Scan button on /job-discovery
    const scanBtn = e.target.closest('#run-discovery-btn');
    if (scanBtn) {
      e.preventDefault();
      e.stopImmediatePropagation();
      const selected = Array.from(document.querySelectorAll('.portal-cb:checked')).map(function (cb) { return cb.value; });
      const minScore = Number(document.getElementById('min-score-range')?.value ?? 0);
      scanBtn.disabled = true;
      showToast('Scanning live job APIs & ATS boards...');
      try {
        const data = await api('/api/jobs/discover', {
          method: 'POST',
          body: JSON.stringify({ portals: selected, minScore }),
        });
        appState = data.state;
        renderGlobalChrome();
        renderCurrentPage();
        const errCount = Array.isArray(data.failedSources) ? data.failedSources.length : 0;
        const errSuffix = errCount > 0 ? ` · ${errCount} source error(s): ${data.failedSources.map(function (f) { return f.name; }).join(', ')}` : '';
        showToast(`Fetched ${data.totalLiveFetched || 0} live jobs; saved ${data.newlyAddedCount} new (${data.duplicatesRemoved} duplicates skipped)${errSuffix}.`);
      } catch (err) {
        showToast(err.message);
      } finally {
        scanBtn.disabled = false;
      }
      return;
    }

    // 7b. Add custom Employer ATS Board URL on /job-discovery
    const addAtsBtn = e.target.closest('#ja-add-ats-btn');
    if (addAtsBtn) {
      e.preventDefault();
      const input = document.getElementById('ja-ats-board-url');
      const url = (input?.value || '').trim();
      if (!url) {
        showToast('Paste a Greenhouse, Lever, or Ashby board URL first.');
        return;
      }
      addAtsBtn.disabled = true;
      try {
        const data = await api('/api/ats/boards', {
          method: 'POST',
          body: JSON.stringify({ url }),
        });
        appState = data.state;
        if (input) input.value = '';
        renderGlobalChrome();
        renderCurrentPage();
        showToast(`Added ${data.board.provider} board "${data.board.slug}" (${data.newlyAddedCount} new live jobs).`);
      } catch (err) {
        showToast(err.message);
      } finally {
        addAtsBtn.disabled = false;
      }
      return;
    }

    // 8. Per-job Prepare Application button on /job-discovery
    const applyJobBtn = e.target.closest('[data-apply-job-id]');
    if (applyJobBtn) {
      e.preventDefault();
      e.stopImmediatePropagation();
      const jobId = applyJobBtn.getAttribute('data-apply-job-id');
      applyJobBtn.disabled = true;
      applyJobBtn.textContent = 'Preparing...';
      try {
        const data = await api('/api/applications/prepare', {
          method: 'POST',
          body: JSON.stringify({ jobId }),
        });
        appState = data.state;
        renderGlobalChrome();
        renderCurrentPage();
        if (data.alreadyExists) {
          showToast('Application already tracked — opening details.');
        } else {
          showToast(`Prepared ${data.application.company} (${data.application.status}). Review & verify after submitting.`);
        }
        if (data.application?.id) void openApplicationDetailModal(data.application.id);
      } catch (err) {
        showToast(err.message);
        applyJobBtn.disabled = false;
        applyJobBtn.textContent = 'Prepare Application';
      }
      return;
    }

    // 9. Approve pending application button on /application-automation
    const approveBtn = e.target.closest('[data-approve-id]');
    if (approveBtn) {
      e.preventDefault();
      e.stopImmediatePropagation();
      const id = approveBtn.getAttribute('data-approve-id');
      try {
        const data = await api(`/api/applications/${encodeURIComponent(id)}/approve`, { method: 'POST' });
        appState = data.state;
        renderGlobalChrome();
        renderCurrentPage();
        showToast('Approved! Open the employer form to submit and record confirmation.');
      } catch (err) {
        showToast(err.message);
      }
      return;
    }

    // 10. Save Verified Candidate Profile on /resume-manager
    if (e.target.closest('#ja-save-profile-btn')) {
      e.preventDefault();
      const payload = {
        fullName: document.getElementById('ja-prof-field-0')?.value || '',
        email: document.getElementById('ja-prof-field-1')?.value || '',
        totalExperience: document.getElementById('ja-prof-field-2')?.value || '',
        skills: document.getElementById('ja-prof-field-3')?.value || '',
        phone: document.getElementById('ja-prof-phone')?.value || '',
        rawText: document.getElementById('ja-opt-rawtext')?.value || '',
      };
      try {
        const data = await api('/api/resumes/profile', { method: 'POST', body: JSON.stringify(payload) });
        appState = data.state;
        document.querySelectorAll('#ja-prof-field-0, #ja-prof-field-1, #ja-prof-field-2, #ja-prof-field-3, #ja-prof-phone').forEach(function (el) { delete el.dataset.jaTouched; });
        renderGlobalChrome();
        renderCurrentPage();
        showToast('Verified candidate profile saved.');
      } catch (err) {
        showToast(err.message);
      }
      return;
    }

    // 12. Preview / Approve tailored resume version
    const previewResBtn = e.target.closest('[data-preview-resume-id]');
    if (previewResBtn) {
      e.preventDefault();
      openResumePreviewModal(previewResBtn.getAttribute('data-preview-resume-id'));
      return;
    }
    const approveResBtn = e.target.closest('[data-approve-resume-id]');
    if (approveResBtn) {
      e.preventDefault();
      const rid = approveResBtn.getAttribute('data-approve-resume-id');
      try {
        const data = await api(`/api/resumes/${encodeURIComponent(rid)}/approve`, { method: 'POST' });
        appState = data.state;
        renderGlobalChrome();
        renderCurrentPage();
        showToast(`Approved "${data.resume.name}" for Auto-Apply & Apply Now.`);
      } catch (err) {
        showToast(err.message);
      }
      return;
    }

    // 13. Open Application Detail / Prep & Outreach Kit modal, Star toggle, Bookmark job, Domain Outreach Kit
    const detailBtn = e.target.closest('[data-open-app-detail]');
    if (detailBtn) {
      e.preventDefault();
      void openApplicationDetailModal(detailBtn.getAttribute('data-open-app-detail'));
      return;
    }
    const starBtn = e.target.closest('[data-toggle-star-id]');
    if (starBtn) {
      e.preventDefault();
      const sid = starBtn.getAttribute('data-toggle-star-id');
      const target = (appState?.applications || []).find(function (a) { return a.id === sid; });
      if (target) {
        try {
          const data = await api(`/api/applications/${encodeURIComponent(sid)}`, {
            method: 'PATCH',
            body: JSON.stringify({ starred: !target.starred }),
          });
          appState = data.state;
          renderCurrentPage();
          showToast(data.application.starred ? `Marked ${target.company} as Priority ★.` : `Removed priority star from ${target.company}.`);
        } catch (err) {
          showToast(err.message);
        }
      }
      return;
    }
    const bmBtn = e.target.closest('[data-bookmark-job-id]');
    if (bmBtn) {
      e.preventDefault();
      const jid = bmBtn.getAttribute('data-bookmark-job-id');
      try {
        const data = await api(`/api/jobs/${encodeURIComponent(jid)}/bookmark`, { method: 'POST' });
        appState = data.state;
        renderCurrentPage();
        showToast(data.saved ? 'Job saved to your bookmarks.' : 'Job removed from bookmarks.');
      } catch (err) {
        showToast(err.message);
      }
      return;
    }
    // 13b. View stored resume PDF modal (used in Resume Manager)
    const viewPdfBtn = e.target.closest('[data-view-pdf-id]');
    if (viewPdfBtn) {
      e.preventDefault();
      openResumePdfModal(viewPdfBtn.getAttribute('data-view-pdf-id'));
      return;
    }

    // 14. Mark all notifications read
    if (e.target.closest('#ja-mark-all-read')) {
      e.preventDefault();
      const data = await api('/api/notifications/read-all', { method: 'POST' });
      appState = data.state;
      renderGlobalChrome();
      renderCurrentPage();
    }

    // 15. Persist portal selection checkboxes on Select All / Deselect All
    if (e.target.closest('#select-all-btn') || e.target.closest('#deselect-all-btn')) {
      setTimeout(async function () {
        const selectedSlugs = Array.from(document.querySelectorAll('.portal-mod-cb:checked')).map(function (c) { return c.value; });
        const data = await api('/api/portals/selection', {
          method: 'POST',
          body: JSON.stringify({ selectedSlugs }),
        });
        appState = data.state;
        renderJobPortalsPage();
      }, 20);
    }
  }, true);

  document.addEventListener('submit', async function (e) {
    if (PATH === '/job-preferences' && e.target.tagName === 'FORM') {
      e.preventDefault();
      e.stopImmediatePropagation();
      const selectedRoles = Array.from(document.querySelectorAll('.role-cb:checked')).map(function (cb) { return cb.value; });
      const customRoles = document.getElementById('custom-roles-input')?.value || '';
      const skills = document.getElementById('custom-skills-input')?.value || '';
      const keywords = document.getElementById('custom-keywords-input')?.value || '';
      const jobTypes = Array.from(document.querySelectorAll('.emp-cb:checked')).map(function (cb) { return cb.value; });
      const workModes = Array.from(document.querySelectorAll('.workmode-cb:checked')).map(function (cb) { return cb.value; });
      const experienceLevels = Array.from(document.querySelectorAll('.exp-cb:checked')).map(function (cb) { return cb.value; });
      const country = document.getElementById('pref-country')?.value || '';
      const stateRegion = document.getElementById('pref-state')?.value || '';
      const cities = document.getElementById('pref-city')?.value || '';
      const salaryCurrency = document.getElementById('salary-currency')?.value || 'INR';
      const salaryPeriod = document.getElementById('salary-period')?.value || 'annual';
      const salaryMin = document.getElementById('salary-min')?.value || '';
      const salaryMax = document.getElementById('salary-max')?.value || '';
      const allowUndisclosedSalary = Boolean(document.getElementById('allow-undisclosed-salary')?.checked);
      const duration = document.getElementById('job-duration')?.value || 'any';
      const customDuration = document.getElementById('custom-duration-input')?.value || '';
      const remoteOnly = Boolean(document.getElementById('remote-only')?.checked);
      const remoteWorldwide = Boolean(document.getElementById('remote-worldwide')?.checked);
      const includeInternships = Boolean(document.getElementById('include-internships')?.checked);
      const includeFresher = Boolean(document.getElementById('include-fresher')?.checked);
      const excludeCompanies = document.getElementById('exclude-companies')?.value || '';
      const excludeIndustries = document.getElementById('exclude-industries')?.value || '';
      const excludeKeywords = document.getElementById('exclude-keywords')?.value || '';
      const excludePreviouslyApplied = Boolean(document.getElementById('exclude-previously-applied')?.checked);

      try {
        const data = await api('/api/preferences', {
          method: 'POST',
          body: JSON.stringify({
            selectedRoles,
            customRoles,
            roles: [selectedRoles.join(', '), customRoles].filter(Boolean).join(', '),
            skills,
            keywords,
            jobTypes,
            workModes,
            experienceLevels,
            experienceLevel: experienceLevels.join(', '),
            country,
            state: stateRegion,
            cities,
            locations: [cities, stateRegion, country].filter(Boolean).join(', '),
            salaryCurrency,
            salaryPeriod,
            salaryMin,
            salaryMax,
            allowUndisclosedSalary,
            duration,
            customDuration,
            remoteOnly,
            remoteWorldwide,
            includeInternships,
            includeFresher,
            excludeCompanies,
            excludeIndustries,
            excludeKeywords,
            excludePreviouslyApplied,
            minScore: Number(appState?.preferences?.minScore ?? 0),
          }),
        });
        appState = data.state;
        renderGlobalChrome();
        renderPreferencesPage();
        const roleCnt = selectedRoles.length + customRoles.split(',').map(function (s) { return s.trim(); }).filter(Boolean).length;
        const skillCnt = skills.split(',').map(function (s) { return s.trim(); }).filter(Boolean).length;
        showToast(`Preferences saved (${roleCnt} role${roleCnt === 1 ? '' : 's'}, ${skillCnt} skill${skillCnt === 1 ? '' : 's'}) · ${data.rescoredJobs || 0} live jobs re-scored.`);
      } catch (err) {
        showToast(err.message);
      }
    }
  }, true);

  document.addEventListener('change', async function (e) {
    // Persist individual portal selection checkbox
    if (e.target.classList && e.target.classList.contains('portal-mod-cb')) {
      const selectedSlugs = Array.from(document.querySelectorAll('.portal-mod-cb:checked')).map(function (c) { return c.value; });
      const data = await api('/api/portals/selection', {
        method: 'POST',
        body: JSON.stringify({ selectedSlugs }),
      });
      appState = data.state;
      renderJobPortalsPage();
      return;
    }

    // Persist & actually parse uploaded resume (PDF, DOCX, TXT, MD) on /resume-manager
    if (e.target.id === 'resume-file-input' && e.target.files && e.target.files.length > 0) {
      const file = e.target.files[0];
      showToast(`Parsing "${file.name}" for ATS & domain matching...`);
      try {
        const contentBase64 = await new Promise(function (resolve, reject) {
          const reader = new FileReader();
          reader.onload = function () { resolve(String(reader.result || '')); };
          reader.onerror = function () { reject(new Error('Could not read file bytes.')); };
          reader.readAsDataURL(file);
        });
        const data = await api('/api/resumes', {
          method: 'POST',
          body: JSON.stringify({ name: file.name, size: file.size, contentBase64 }),
        });
        appState = data.state;
        document.querySelectorAll('#ja-prof-field-0, #ja-prof-field-1, #ja-prof-field-2, #ja-prof-field-3, #ja-prof-phone').forEach(function (el) {
          delete el.dataset.jaTouched;
        });
        renderGlobalChrome();
        renderCurrentPage();
        const skillCount = (data.resume?.skills || []).length;
        const warnNote = data.warnings?.length ? ` (${data.warnings[0]})` : '';
        showToast(`Parsed "${file.name}" — ${skillCount} skill(s) extracted, ATS ${data.resume?.atsScore || 0}/100${warnNote}`, 3500);
      } catch (err) {
        showToast(err.message);
      }
      return;
    }

    // Inline status update on Application Tracker
    if (e.target.hasAttribute && e.target.hasAttribute('data-inline-status-id')) {
      const aid = e.target.getAttribute('data-inline-status-id');
      const nextStatus = e.target.value;
      try {
        const data = await api(`/api/applications/${encodeURIComponent(aid)}`, {
          method: 'PATCH',
          body: JSON.stringify({ status: nextStatus }),
        });
        appState = data.state;
        renderGlobalChrome();
        renderCurrentPage();
        showToast(`Status updated to ${nextStatus} (synced with Excel).`);
      } catch (err) {
        showToast(err.message);
      }
      return;
    }

    // Re-filter live tables on change
    if (['apply-type-filter', 'status-filter', 'platform-filter'].includes(e.target.id)) {
      renderCurrentPage();
    }
  });

  document.addEventListener('input', function (e) {
    if (['job-search', 'table-search', 'min-score-range'].includes(e.target.id)) {
      renderCurrentPage();
    }
  });

  // Boot
  ensureModals();
  fetchState().catch(function (err) {
    console.warn('Could not load AI JobApply state:', err);
  });
})();
