/*
 * FAPGT 內網擴充整合模組（純靜態安全設計）
 * - 所有接口在未填入 URL 時皆為安全略過（Graceful No-Op），不影響離線雙擊使用。
 * - Telemetry 僅傳送隨機 sessionId、頁面代號、停留秒數與事件類型，嚴禁包含個資或表單填寫內容。
 */
(function () {
  'use strict';

  let currentPageCode = '';
  let pageEnteredAt = Date.now();
  let telemetryUrlGetter = null;
  let telemetryVersion = '';
  let telemetryInitialized = false;

  function getSessionId() {
    try {
      const key = 'fapgt.telemetry.sid';
      let sid = sessionStorage.getItem(key);
      if (!sid) {
        sid = (typeof crypto !== 'undefined' && crypto.randomUUID)
          ? crypto.randomUUID()
          : `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`;
        sessionStorage.setItem(key, sid);
      }
      return sid;
    } catch {
      return `anon-${Date.now().toString(36)}`;
    }
  }

  function postWebhook(url, payload, version) {
    if (!url) return Promise.resolve(false);
    try {
      return fetch(url, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({
          ...payload,
          version: version || '',
          sentAt: new Date().toISOString()
        }),
        keepalive: true
      }).then(r => r.ok).catch(() => false);
    } catch {
      return Promise.resolve(false);
    }
  }

  function sendTelemetry(eventType, pageCode, dwellSec) {
    const url = typeof telemetryUrlGetter === 'function' ? telemetryUrlGetter() : '';
    if (!url || !pageCode) return;
    const body = JSON.stringify({
      sessionId: getSessionId(),
      event: eventType,
      pageCode: String(pageCode),
      dwellSec: Math.max(0, Math.round(dwellSec || 0)),
      version: telemetryVersion || '',
      sentAt: new Date().toISOString()
    });
    try {
      if (typeof navigator !== 'undefined' && typeof navigator.sendBeacon === 'function') {
        const blob = new Blob([body], { type: 'application/json' });
        navigator.sendBeacon(url, blob);
      } else {
        fetch(url, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body, keepalive: true }).catch(() => {});
      }
    } catch {
      /* ignore */
    }
  }

  function initTelemetry(getUrl, version) {
    telemetryUrlGetter = getUrl;
    telemetryVersion = version || '';
    if (telemetryInitialized) return;
    telemetryInitialized = true;
    if (typeof window !== 'undefined') {
      window.addEventListener('pagehide', () => {
        if (!currentPageCode) return;
        const dwellSec = (Date.now() - pageEnteredAt) / 1000;
        sendTelemetry('pagehide', currentPageCode, dwellSec);
      });
    }
  }

  function trackPage(pageCode) {
    if (!pageCode) return;
    const now = Date.now();
    if (currentPageCode && currentPageCode !== pageCode) {
      sendTelemetry('page_leave', currentPageCode, (now - pageEnteredAt) / 1000);
      currentPageCode = pageCode;
      pageEnteredAt = now;
      sendTelemetry('page_view', pageCode, 0);
    } else if (!currentPageCode) {
      currentPageCode = pageCode;
      pageEnteredAt = now;
      sendTelemetry('page_view', pageCode, 0);
    }
  }

  function loadExistingProjects(apiUrl) {
    if (!apiUrl || typeof fetch !== 'function') return Promise.resolve(false);
    return fetch(apiUrl, { method: 'GET', headers: { Accept: 'application/json' } })
      .then(r => (r.ok ? r.json() : null))
      .then(data => {
        const items = Array.isArray(data) ? data : (Array.isArray(data?.projects) ? data.projects : null);
        if (!items || !items.length) return false;
        const existing = Array.isArray(window.EXISTING_PROJECTS) ? window.EXISTING_PROJECTS : [];
        const seen = new Set(existing.map(x => String(x || '').trim()).filter(Boolean));
        items.forEach(x => {
          const name = String(typeof x === 'string' ? x : (x?.name || x?.Title || '')).trim();
          if (name && !seen.has(name)) {
            seen.add(name);
            existing.push(name);
          }
        });
        window.EXISTING_PROJECTS = existing;
        return true;
      })
      .catch(() => false);
  }

  window.FAPGT_INTEGRATIONS = {
    postWebhook,
    initTelemetry,
    trackPage,
    loadExistingProjects
  };
})();
