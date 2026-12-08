/* ==========================================================================
   SAHATE — koneksi Google Apps Script (environment uji coba / produksi)
   Dimuat setelah app.js. Menyimpan seluruh database sebagai satu JSON:
    - Uji coba lokal : tanpa jaringan, memakai data contoh di perangkat.
    - Online         : memuat & menyimpan ke ruang environment terkait.
   ========================================================================== */
window.SAHATE = window.SAHATE || {};

(function (S) {
  'use strict';

  const CFG = window.SAHATE_CONFIG || {};
  const RUNTIME_ENVIRONMENT = S.runtime && S.runtime.environment === 'trial' ? 'trial' : 'production';
  const CONFIG_ENVIRONMENT = String(CFG.environment || RUNTIME_ENVIRONMENT).toLowerCase() === 'trial' ? 'trial' : 'production';
  const CONN_KEY = 'sahate_conn_' + CONFIG_ENVIRONMENT + '_v2';
  const CLIENT_KEY = 'sahate_client_id_v1';
  const U = S.ui;

  /* Di Blogger, konten halaman berada di dalam .post-body yang sering memiliki
     max-width/transform. Pindahkan lapisan aplikasi langsung ke <body> agar
     benar-benar full-screen dan tidak terpengaruh tema. */
  function detachRoot() {
    const root = document.getElementById('sahate-root');
    if (root && root.parentNode && root.parentNode !== document.body) {
      try { document.body.appendChild(root); } catch (e) { /* ignore */ }
    }
  }
  if (document.body) detachRoot();
  else document.addEventListener('DOMContentLoaded', detachRoot);

  let stored = {};
  try { stored = JSON.parse(localStorage.getItem(CONN_KEY) || '{}') || {}; } catch (e) { stored = {}; }

  let clientId = '';
  try {
    clientId = localStorage.getItem(CLIENT_KEY) || '';
    if (!clientId) {
      clientId = 'c_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 8);
      localStorage.setItem(CLIENT_KEY, clientId);
    }
  } catch (e) { clientId = 'c_anon'; }

  const state = {
    /* Nilai dari blok KONFIGURASI APLIKASI (window.SAHATE_GAS) diutamakan.
       Pengaturan dialog tetap dipakai bila konfigurasi berkas masih kosong. */
    apiUrl: CFG.apiUrl || stored.apiUrl || '',
    token: CFG.token || stored.token || '',
    musicUrl: CFG.musicUrl || stored.musicUrl || '',
    mode: CFG.mode || stored.mode || (CONFIG_ENVIRONMENT === 'trial' ? 'preview' : 'live'),
    environment: CONFIG_ENVIRONMENT,
    revision: Number(stored.revision || 0),
    updatedAt: stored.updatedAt || null,
    ready: false,
    applying: false,
    dirty: false,
    saving: false,
    timer: null,
    pollTimer: null,
    lastErrorAt: 0,
    lastError: ''
  };

  if (state.musicUrl) {
    try { U.music.setSource(state.musicUrl); } catch (e) { /* ignore */ }
  }

  function isLive() { return state.mode === 'live' && !!state.apiUrl; }
  function isPreview() { return CONFIG_ENVIRONMENT === 'trial' && !isLive(); }

  function saveSettings(patch) {
    if (patch) {
      Object.keys(patch).forEach(function (k) { state[k] = patch[k]; });
    }
    try {
      localStorage.setItem(CONN_KEY, JSON.stringify({
        apiUrl: state.apiUrl, token: state.token, musicUrl: state.musicUrl,
      mode: state.mode, environment: state.environment,
      revision: state.revision, updatedAt: state.updatedAt
      }));
    } catch (e) { /* ignore */ }
  }

  /* ------------------------------------------------------------------------
   * Transport
   * ---------------------------------------------------------------------- */
  function normalizeUrl(url) {
    let value = String(url || '').trim();
    if (!value) return '';
    if (value.charAt(value.length - 1) === '/') value = value.slice(0, -1);
    return value;
  }

  function withQuery(url, params) {
    const sep = url.indexOf('?') === -1 ? '?' : '&';
    return url + sep + Object.keys(params).filter(function (k) {
      return params[k] !== undefined && params[k] !== null;
    }).map(function (k) {
      return encodeURIComponent(k) + '=' + encodeURIComponent(params[k]);
    }).join('&');
  }

  function jsonp(url, params, timeoutMs) {
    return new Promise(function (resolve, reject) {
      const cbName = 'sahate_cb_' + Date.now().toString(36) + '_' + Math.floor(Math.random() * 1e6);
      let finished = false;
      let script = null;

      function cleanup() {
        if (finished) return;
        finished = true;
        try { delete window[cbName]; } catch (e) { window[cbName] = undefined; }
        if (script && script.parentNode) script.parentNode.removeChild(script);
        clearTimeout(timer);
      }

      const timer = setTimeout(function () {
        cleanup();
        reject(new Error('Waktu koneksi habis. Periksa URL dan koneksi internet.'));
      }, timeoutMs || 20000);

      window[cbName] = function (data) {
        cleanup();
        resolve(data);
      };

      script = document.createElement('script');
      script.src = withQuery(url, Object.assign({}, params, { callback: cbName }));
      script.async = true;
      script.onerror = function () {
        cleanup();
        reject(new Error('Tidak dapat menghubungi server. Periksa URL Web App.'));
      };
      document.head.appendChild(script);
    });
  }

  function apiLoad(url, token, environment) {
    return jsonp(normalizeUrl(url), {
      action: 'load', token: token || '', environment: environment || CONFIG_ENVIRONMENT
    });
  }

  function apiPing(url, token, environment) {
    return jsonp(normalizeUrl(url), {
      action: 'ping', token: token || '', environment: environment || CONFIG_ENVIRONMENT
    });
  }

  async function apiSave(payload, keepalive) {
    const body = JSON.stringify(payload);
    try {
      const res = await fetch(normalizeUrl(state.apiUrl), {
        method: 'POST',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: body,
        redirect: 'follow',
        keepalive: !!keepalive
      });
      if (!res.ok) {
        const err = new Error('Server mengembalikan status ' + res.status);
        err.isHttp = true;
        throw err;
      }
      const text = await res.text();
      return JSON.parse(text);
    } catch (firstErr) {
      if (firstErr && (firstErr.isHttp || firstErr instanceof SyntaxError)) throw firstErr;
      // Sebagian peramban memblokir pembacaan respons lintas-origin.
      // Kirim ulang tanpa membaca respons (tulis tetap diproses Apps Script).
      await fetch(normalizeUrl(state.apiUrl), {
        method: 'POST',
        mode: 'no-cors',
        headers: { 'Content-Type': 'text/plain;charset=utf-8' },
        body: body,
        keepalive: !!keepalive
      });
      return { ok: true, unverified: true };
    }
  }

  /* ------------------------------------------------------------------------
   * Sinkronisasi
   * ---------------------------------------------------------------------- */
  function syncError(message) {
    const now = Date.now();
    if (now - state.lastErrorAt < 8000) return;
    state.lastErrorAt = now;
    state.lastError = message;
    U.toast(message, 'error');
  }

  function verifyEnvironmentResponse(res) {
    if (!res || String(res.environment || '').toLowerCase() !== state.environment) {
      throw new Error('Backend belum mendukung pemisahan mode. Deploy Code.gs terbaru terlebih dahulu.');
    }
  }

  function applyRemote(res) {
    state.applying = true;
    let ok = false;
    try { ok = S.store.hydrate(res.db); } catch (e) { ok = false; }
    state.applying = false;
    if (!ok) {
      syncError('Data dari server tidak valid. Data lokal tetap dipakai.');
      return false;
    }
    state.revision = Number(res.revision || 0);
    state.updatedAt = res.updatedAt || new Date().toISOString();
    saveSettings();
    if (!S.store.currentUser()) S.store.logout();
    state.ready = true;
    /* Jangan menghancurkan elemen <video> saat polling. Selain menghentikan
       pemutaran, render ulang akan mengembalikan panel edukasi ke tab awal. */
    const hash = String(location.hash || '');
    const watchingEducationVideo = hash.indexOf('#/app/edukasi') === 0 &&
      /(?:\?|&)tab=video(?:&|$)/.test(hash);
    if (!watchingEducationVideo) S.reload();
    return true;
  }

  async function loadRemote(silent) {
    if (!isLive()) return;
    if (!silent) state.ready = false;
    try {
      const res = await apiLoad(state.apiUrl, state.token, state.environment);
      if (!res || !res.ok) throw new Error((res && res.error) || 'Gagal memuat database.');
      verifyEnvironmentResponse(res);
      if (state.dirty || state.saving) {
        state.ready = true;
        return;
      }
      if (res.db) {
        const changed = applyRemote(res);
        if (changed && !silent) {
          U.toast('Database terhubung. Data terbaru dimuat.', 'success');
        }
      } else {
        state.revision = Number(res.revision || 0);
        state.updatedAt = res.updatedAt || null;
        if (state.environment === 'production') {
          /* Produksi selalu dimulai dari server yang kosong. Jangan pernah
             mengunggah cache lokal lama/demo ke wadah produksi. */
          state.applying = true;
          S.store.hydrate({
            version: 1, users: [], patients: [], health: {}, readings: [],
            meds: [], medLogs: [], reminders: [], selfLogs: {}, screenings: [],
            followups: [], nursing: [], eduLogs: [], activity: {},
            settings: { music: false }, createdAt: new Date().toISOString()
          });
          state.applying = false;
          state.dirty = false;
          clearTimeout(state.timer);
          state.ready = true;
          S.reload();
          if (!silent) U.toast('Database produksi masih kosong. Siap menerima data pasien baru.', 'info');
          return;
        }
        state.ready = true;
        if (!silent) U.toast('Database uji coba kosong. Data contoh akan diunggah.', 'info');
        pushNow();
      }
    } catch (err) {
      /* Jangan mengizinkan penyimpanan ke endpoint yang belum terverifikasi
         mendukung ruang environment ini. Data lokal tetap dapat dibaca,
         tetapi tidak akan dikirim ke server yang salah. */
      state.ready = false;
      state.lastError = err.message || 'Koneksi gagal.';
      syncError('Database belum terverifikasi. Data lokal tidak dikirim agar mode tetap terpisah.');
    }
  }

  function startPolling() {
    clearInterval(state.pollTimer);
    if (!isLive()) return;
    state.pollTimer = setInterval(async function () {
      if (document.visibilityState === 'hidden' || state.saving || state.dirty) return;
      try {
        const ping = await apiPing(state.apiUrl, state.token);
        if (ping && ping.ok && (!state.ready || Number(ping.revision || 0) !== state.revision) && !state.saving && !state.dirty) {
          loadRemote(true);
        }
      } catch (e) { /* ignore transient poll error */ }
    }, 5000);
  }

  function schedule(ms) {
    if (!isLive()) return;
    clearTimeout(state.timer);
    state.timer = setTimeout(pushNow, ms == null ? 250 : ms);
  }

  function markDirty() {
    if (!isLive() || !state.ready || state.applying) return;
    state.dirty = true;
    schedule();
  }

  async function pushNow(keepalive) {
    if (!isLive() || !state.ready) return;
    if (state.saving) {
      state.dirty = true;
      if (!keepalive) schedule(400);
      return;
    }
    clearTimeout(state.timer);
    state.timer = null;
    state.saving = true;
    state.dirty = false;
    try {
      const res = await apiSave({
        action: 'save',
        token: state.token,
        environment: state.environment,
        db: S.store.db(),
        baseRevision: state.revision,
        client: clientId
      }, keepalive);
       state.saving = false;
       if (res && res.conflict) {
         state.dirty = false;
         loadRemote(true);
         return;
       }
       if (!res || !res.ok) throw new Error((res && res.error) || 'Server menolak penyimpanan.');
       if (!res.unverified) verifyEnvironmentResponse(res);
       state.revision = res.unverified ? state.revision + 1 : Number(res.revision || state.revision + 1);
      state.updatedAt = res.updatedAt || new Date().toISOString();
      state.lastError = '';
      saveSettings();
      if (state.dirty) schedule(400);
    } catch (err) {
      state.saving = false;
      state.dirty = true;
      syncError('Gagal menyimpan ke database. Data tetap aman di perangkat ini.');
      schedule(8000);
    }
  }

  /* ------------------------------------------------------------------------
   * Status & pengaturan
   * ---------------------------------------------------------------------- */
  function updatedLabel() {
    if (!state.updatedAt) return 'belum disinkronkan';
    try { return S.fmtDateTime(state.updatedAt); } catch (e) { return 'tersinkron'; }
  }

  function landingHtml() {
    const live = isLive();
    const environmentLabel = CONFIG_ENVIRONMENT === 'trial' ? 'uji coba' : 'produksi';
    const statusLabel = live
      ? 'Database ' + environmentLabel + ' terhubung'
      : (CONFIG_ENVIRONMENT === 'trial' ? 'Mode Uji Coba' : 'Produksi belum terhubung');
    return '<div class="conn-line">' +
      '<span class="conn-dot ' + (live ? 'live' : 'preview') + '"></span>' +
      '<span class="conn-text"><b>' + statusLabel + '</b>' +
        '<small>' + (live
          ? 'Tersinkron ' + S.esc(updatedLabel())
          : (CONFIG_ENVIRONMENT === 'trial' ? 'Data uji coba · tanpa server' : 'Data produksi · belum tersinkron')) + '</small>' +
      '</span>' +
      '<button type="button" class="conn-btn" data-open-conn>' +
        (live ? 'Pengaturan' : 'Hubungkan Database') + '</button>' +
    '</div>';
  }

  function connStatusHtml() {
    const live = isLive();
    const environmentLabel = CONFIG_ENVIRONMENT === 'trial' ? 'uji coba' : 'produksi';
    return '<div class="conn-status-row">' +
      '<span class="conn-dot ' + (live ? 'live' : 'preview') + '"></span>' +
      '<span>' + (live ? 'Terhubung ke database ' + environmentLabel : (CONFIG_ENVIRONMENT === 'trial' ? 'Mode Uji Coba (data lokal)' : 'Produksi (data lokal sementara)')) + '</span>' +
      '<span class="conn-status-time">' + (live ? S.esc(updatedLabel()) : 'tanpa server') + '</span>' +
    '</div>';
  }

  function connBody() {
    return '<div class="field"><label for="conn-url">URL Web App Apps Script</label>' +
        '<input class="input" id="conn-url" type="url" inputmode="url" autocomplete="off" ' +
          'placeholder="https://script.google.com/macros/s/…/exec" value="' + S.esc(state.apiUrl) + '">' +
      '</div>' +
      '<div class="field"><label for="conn-token">Token API</label>' +
        '<input class="input" id="conn-token" type="text" autocomplete="off" ' +
          'placeholder="Sama dengan TOKEN di Code.gs" value="' + S.esc(state.token) + '">' +
      '</div>' +
      '<div class="field"><label for="conn-music">URL Lagu MP3 <span class="opt">(opsional)</span></label>' +
        '<input class="input" id="conn-music" type="url" inputmode="url" autocomplete="off" ' +
          'placeholder="https://…/lagu-sahate.mp3" value="' + S.esc(state.musicUrl) + '">' +
      '</div>' +
      '<p class="conn-hint">Tempel URL yang diakhiri <b>/exec</b> dari menu Deploy. ' +
        'Lagu di-host terpisah (mis. Google Drive/GitHub) karena Blogger tidak menyimpan berkas audio.</p>' +
      '<div class="conn-result" id="conn-result"></div>' +
      (CONFIG_ENVIRONMENT === 'trial' && !isLive() ? '<div class="conn-demo-line"><button type="button" class="link-btn" id="conn-demo">Muat ulang data contoh</button></div>' : '');
  }

  function showResult(kind, text) {
    const el = document.getElementById('conn-result');
    if (!el) return;
    el.className = 'conn-result show ' + kind;
    el.textContent = text;
  }

  function openConnModal() {
    U.modal({
      title: 'Koneksi Database',
       subtitle: CONFIG_ENVIRONMENT === 'trial'
         ? 'Mode uji coba memakai wadah terpisah. Hubungkan jika ingin menyimpan ke sheet uji coba.'
         : 'Mode produksi memakai database pasien asli. Data lokal sementara tidak dikirim sebelum koneksi berhasil.',
      body: connStatusHtml() + connBody(),
      footer: '<button type="button" class="btn btn-outline" data-modal-close>Tutup</button>' +
         (CONFIG_ENVIRONMENT === 'trial' && isLive() ? '<button type="button" class="btn btn-ghost" id="conn-disconnect">Kembali ke Mode Uji Coba Lokal</button>' : '') +
        '<button type="button" class="btn btn-outline" id="conn-test">Tes Koneksi</button>' +
        '<button type="button" class="btn btn-primary" id="conn-save">Simpan &amp; Hubungkan</button>',
      onMount: function (dialog) {
        const url = dialog.querySelector('#conn-url');
        const token = dialog.querySelector('#conn-token');
        const music = dialog.querySelector('#conn-music');
        const testBtn = dialog.querySelector('#conn-test');
        const saveBtn = dialog.querySelector('#conn-save');
        const discBtn = dialog.querySelector('#conn-disconnect');
        const demoBtn = dialog.querySelector('#conn-demo');

        testBtn.addEventListener('click', function () {
          const value = normalizeUrl(url.value);
          if (!value) { showResult('err', 'Isi URL Web App terlebih dahulu.'); return; }
          testBtn.disabled = true;
          showResult('wait', 'Menghubungi server…');
           apiPing(value, token.value.trim(), state.environment).then(function (res) {
             testBtn.disabled = false;
             if (!res || !res.ok) throw new Error((res && res.error) || 'Server menolak permintaan.');
             verifyEnvironmentResponse(res);
             showResult('ok', 'Terhubung. Revisi data: ' + (res.revision || 0) +
              (res.updatedAt ? ' · ' + S.fmtDateTime(res.updatedAt) : ''));
          }).catch(function (err) {
            testBtn.disabled = false;
            showResult('err', err.message || 'Koneksi gagal.');
          });
        });

        saveBtn.addEventListener('click', function () {
          const value = normalizeUrl(url.value);
          if (!value) { showResult('err', 'URL Web App wajib diisi.'); return; }
          if (!/^https:\/\//i.test(value)) { showResult('err', 'URL harus diawali https://'); return; }
          saveSettings({
            apiUrl: value,
            token: token.value.trim(),
            musicUrl: music.value.trim(),
            mode: 'live',
            revision: 0,
            updatedAt: null
          });
          try { U.music.setSource(state.musicUrl); } catch (e) { /* ignore */ }
          U.closeModal(true);
          clearTimeout(state.timer);
          state.dirty = false;
          state.ready = false;
           U.toast('Menghubungkan ke database…', 'info');
           loadRemote();
           startPolling();
        });

        if (discBtn) {
          discBtn.addEventListener('click', function () {
            U.confirm({
               title: 'Kembali ke Mode Uji Coba Lokal?',
               message: 'Aplikasi berhenti menyinkronkan ke sheet uji coba. Data yang sudah ada tetap tersimpan di wadah uji coba ini.',
               confirmText: 'Ya, Mode Uji Coba',
              onConfirm: function () {
                state.mode = 'preview';
                state.ready = false;
                state.dirty = false;
                clearTimeout(state.timer);
                clearInterval(state.pollTimer);
                saveSettings();
                 U.toast('Mode Uji Coba lokal aktif. Data di perangkat tetap di wadah uji coba.', 'info');
                S.reload();
                openConnModal();
              }
            });
          });
        }

        if (demoBtn) {
          demoBtn.addEventListener('click', function () {
            U.confirm({
              title: 'Muat ulang data contoh?',
              message: 'Seluruh data lokal akan diganti dengan data demo awal. Tindakan ini tidak menghapus data di server.',
              confirmText: 'Muat Data Contoh',
              tone: 'danger',
              onConfirm: function () {
                state.applying = true;
                S.store.resetAll();
                state.applying = false;
                S.store.logout();
                S.reload();
                U.toast('Data contoh berhasil dimuat ulang.', 'success');
              }
            });
          });
        }

        setTimeout(function () { try { url.focus(); } catch (e) { /* ignore */ } }, 80);
      }
    });
  }

  /* ------------------------------------------------------------------------
   * Binding & boot
   * ---------------------------------------------------------------------- */
  document.addEventListener('click', function (e) {
    const trigger = e.target.closest('[data-open-conn]');
    if (trigger) {
      e.preventDefault();
      openConnModal();
    }
  });

  function boot() {
    if (!isLive()) return;
    loadRemote();
    startPolling();
  }

  window.addEventListener('online', function () {
    if (!isLive()) return;
    if (state.dirty) pushNow();
    else loadRemote(true);
  });

  document.addEventListener('visibilitychange', function () {
    if (document.visibilityState === 'visible' && isLive() && state.dirty) pushNow();
    if (document.visibilityState === 'hidden' && isLive() && state.ready && (state.dirty || state.timer)) pushNow(true);
  });

  window.addEventListener('pagehide', function () {
    if (isLive() && state.ready && (state.dirty || state.timer)) pushNow(true);
  });

  if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', boot);
  } else {
    setTimeout(boot, 0);
  }

  S.sync = {
    landingHtml: landingHtml,
    isLive: isLive,
    isPreview: isPreview,
    markDirty: markDirty,
    load: loadRemote,
    save: pushNow, refresh: function () { return loadRemote(true); },
    ping: function (url, token) { return apiPing(url, token); },
    open: openConnModal,
    getInfo: function () {
      return {
         mode: state.mode, environment: state.environment, live: isLive(), apiUrl: state.apiUrl,
        revision: state.revision, updatedAt: state.updatedAt,
        ready: state.ready, dirty: state.dirty, saving: state.saving,
        musicUrl: state.musicUrl
      };
    }
  };
})(window.SAHATE);
