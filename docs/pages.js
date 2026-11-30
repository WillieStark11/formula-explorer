(() => {
  const host = location.hostname.match(/^([a-z0-9-]+)\.github\.io$/i);
  const project = location.pathname.split('/')[1];
  if (!host || !/^[a-z0-9_.-]+$/i.test(project)) return;
  const repo = document.querySelector('[data-repository]');
  repo.href = 'https://github.com/' + host[1] + '/' + project;
  repo.hidden = false;
})();
(() => {
  'use strict';
  // No cookies, browser storage, fingerprint, visitor ID, or query parameters.
  if (!/^[a-z0-9-]+\.github\.io$/i.test(location.hostname) || navigator.doNotTrack === '1' || navigator.globalPrivacyControl || navigator.webdriver) return;
  let sentView = false;
  const device = () => matchMedia('(pointer:coarse)').matches ? (innerWidth < 768 ? 'mobile' : 'tablet') : 'desktop';
  function send(event, file = '') {
    let referrer = '';
    try { referrer = new URL(document.referrer).origin; } catch { /* Direct visit. */ }
    const payload = JSON.stringify({id: crypto.randomUUID(), event, file, referrer, device: device()});
    fetch('https://formula-explorer-excel.soslan-fidarov.chatgpt.site/api/metrics', {method: 'POST', headers: {'Content-Type': 'application/json'}, credentials: 'omit', referrerPolicy: 'no-referrer', keepalive: true, body: payload}).catch(() => {});
  }
  function view() {
    if (sentView || document.visibilityState !== 'visible' || document.prerendering) return;
    sentView = true; send('pageview');
  }
  view();
  document.addEventListener('visibilitychange', view);
  document.addEventListener('prerenderingchange', view);
  document.addEventListener('click', event => {
    if (!event.isTrusted) return;
    const link = event.target instanceof Element ? event.target.closest('a[download]') : null;
    if (!link) return;
    const url = new URL(link.href, location.href);
    const local = url.href.startsWith(new URL('downloads/', document.baseURI).href);
    const archived = url.origin === 'https://formula-explorer-excel.soslan-fidarov.chatgpt.site' && /^\/downloads\/FormulaExplorer-0\.5\.7-(?:Setup\.exe|portable\.zip)$/.test(url.pathname);
    if (!local && !archived) return;
    const file = url.pathname.split('/').pop();
    if (/^FormulaExplorer-\d+\.\d+\.\d+-(Setup\.exe|portable\.zip)$/.test(file)) send('download', file);
  });
})();
