(function () {
  "use strict";

  const E = window.ExamEngine;
  const STORAGE_TOKEN_KEY = "aogu_exam_admin_pat";
  const STORAGE_REPO_KEY = "aogu_exam_admin_repo_cfg";

  const state = {
    hasWriteAccess: false,
    authenticatedUser: "",
    staged: null, // { file, parsed, analysis, months, payloadJs, exportDateDisplay, exportDateIso }
    commits: [],
    pagesPollTimer: null
  };

  function esc(str) {
    return String(str === null || str === undefined ? "" : str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function showToast(msg, type) {
    const container = document.getElementById("toastContainer");
    const el = document.createElement("div");
    el.className = `toast ${type === "ok" ? "toast-ok" : type === "danger" ? "toast-danger" : ""}`;
    el.textContent = msg;
    container.appendChild(el);
    setTimeout(() => {
      el.style.opacity = "0";
      el.style.transition = "opacity 0.25s";
      setTimeout(() => el.remove(), 260);
    }, 4200);
  }

  function utf8ToBase64(str) {
    const bytes = new TextEncoder().encode(str);
    let binary = "";
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) {
      binary += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return btoa(binary);
  }

  function base64ToUtf8(b64) {
    const clean = String(b64 || "").replace(/\s/g, "");
    const binary = atob(clean);
    const bytes = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
    return new TextDecoder("utf-8").decode(bytes);
  }

  function getRepoConfig() {
    return {
      owner: document.getElementById("ghOwner").value.trim() || "Steam-G",
      repo: document.getElementById("ghRepo").value.trim() || "aogu-exam-dashboard",
      branch: document.getElementById("ghBranch").value.trim() || "main",
      path: document.getElementById("ghPath").value.trim() || "data/baseline-data.js"
    };
  }

  function getToken() {
    return document.getElementById("ghTokenInput").value.trim();
  }

  function saveRepoConfig() {
    const cfg = getRepoConfig();
    document.getElementById("repoTargetLabel").innerHTML =
      `Репозиторий: <strong>${esc(cfg.owner)}/${esc(cfg.repo)}</strong> (ветка <strong>${esc(cfg.branch)}</strong>)`;
    try { localStorage.setItem(STORAGE_REPO_KEY, JSON.stringify(cfg)); } catch (_) {}
  }

  async function ghApi(endpoint, options) {
    const token = getToken();
    const headers = {
      Accept: "application/vnd.github+json",
      "X-GitHub-Api-Version": "2022-11-28"
    };
    if (token) headers.Authorization = `Bearer ${token}`;
    if (options && options.body) headers["Content-Type"] = "application/json";

    const res = await fetch(`https://api.github.com${endpoint}`, {
      method: (options && options.method) || "GET",
      headers,
      body: options && options.body ? JSON.stringify(options.body) : undefined,
      cache: "no-store"
    });

    const text = await res.text();
    let json = null;
    try { json = text ? JSON.parse(text) : null; } catch (_) {}

    if (!res.ok) {
      const errMsg = (json && json.message) || `HTTP ${res.status}`;
      const err = new Error(errMsg);
      err.status = res.status;
      throw err;
    }
    return json;
  }

  // ---------- Auth Verification ----------
  async function verifyAuth(silent) {
    const token = getToken();
    const pill = document.getElementById("authStatusPill");

    if (!token) {
      state.hasWriteAccess = false;
      state.authenticatedUser = "";
      pill.className = "pill pill-muted";
      pill.textContent = "Токен не введен";
      renderHistory();
      return false;
    }

    if (document.getElementById("chkRememberToken").checked) {
      try { localStorage.setItem(STORAGE_TOKEN_KEY, token); } catch (_) {}
    } else {
      try { localStorage.removeItem(STORAGE_TOKEN_KEY); } catch (_) {}
    }

    pill.className = "pill pill-warning";
    pill.textContent = "Проверка доступа...";

    try {
      const cfg = getRepoConfig();
      const repoInfo = await ghApi(`/repos/${encodeURIComponent(cfg.owner)}/${encodeURIComponent(cfg.repo)}`);
      const canPush = Boolean(repoInfo && repoInfo.permissions && (repoInfo.permissions.push || repoInfo.permissions.admin));

      let login = cfg.owner;
      try {
        const userInfo = await ghApi("/user");
        if (userInfo && userInfo.login) login = userInfo.login;
      } catch (_) {
        // Fine-grained PAT scoped only to repository contents may not have /user read scope — that is OK!
      }

      state.hasWriteAccess = canPush;
      state.authenticatedUser = login;

      if (canPush) {
        pill.className = "pill pill-ok";
        pill.textContent = `✅ Подключен (${login} • запись разрешена)`;
        if (!silent) showToast("Доступ к репозиторию подтвержден. Можно публиковать выгрузки.", "ok");
      } else {
        pill.className = "pill pill-critical";
        pill.textContent = "⚠ Нет прав записи (Contents: Read and write)";
        if (!silent) showToast("Токен валиден, но у него нет прав на запись в репозиторий.", "danger");
      }
      renderHistory();
      return canPush;
    } catch (err) {
      state.hasWriteAccess = false;
      pill.className = "pill pill-critical";
      pill.textContent = `❌ Ошибка: ${err.message}`;
      if (!silent) showToast(`Ошибка авторизации GitHub: ${err.message}`, "danger");
      renderHistory();
      return false;
    }
  }

  // ---------- File Handling & Preview ----------
  function formatLocalDateTime(ms) {
    const dt = new Date(ms);
    const p2 = (n) => (n < 10 ? "0" + n : String(n));
    return {
      display: `${p2(dt.getDate())}.${p2(dt.getMonth() + 1)}.${dt.getFullYear()} ${p2(dt.getHours())}:${p2(dt.getMinutes())}`,
      iso: dt.toISOString()
    };
  }

  function handleAdminFile(file) {
    if (!file) return;
    if (typeof window.XLSX === "undefined") {
      showToast("Библиотека SheetJS не загружена.", "danger");
      return;
    }

    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const wb = window.XLSX.read(data, { type: "array", cellDates: false });
        const parsed = E.parseWorkbook(wb, file.name, window.XLSX);
        if (!parsed.events.length) {
          throw new Error("В файле не найдено ни одной строки с экзаменами.");
        }

        const fromName = E.extractExportDateFromFilename(file.name);
        let exportDateDisplay = "";
        let exportDateIso = "";
        let dateOrigin = "";

        if (fromName) {
          exportDateDisplay = fromName.display;
          exportDateIso = fromName.iso;
          dateOrigin = "filename";
        } else {
          const fallbackDt = formatLocalDateTime(file.lastModified || Date.now());
          exportDateDisplay = fallbackDt.display;
          exportDateIso = fallbackDt.iso;
          dateOrigin = "lastModified";
        }

        const months = E.extractAvailableMonths(parsed.events);
        const analysis = E.analyzeSchedule(parsed.events, { includeOnlineProctor: false });

        state.staged = {
          file,
          parsed,
          analysis,
          months,
          exportDateDisplay,
          exportDateIso,
          dateOrigin
        };

        renderPreview();
        showToast(`Файл «${file.name}» разобран: ${parsed.events.length} событий.`, "ok");
      } catch (err) {
        console.error(err);
        showToast(`Ошибка чтения Excel: ${err.message}`, "danger");
      }
    };
    reader.readAsArrayBuffer(file);
  }

  function renderPreview() {
    const box = document.getElementById("previewBox");
    if (!state.staged) {
      box.hidden = true;
      return;
    }
    const { file, parsed, analysis, months, exportDateDisplay, dateOrigin } = state.staged;
    const k = analysis.kpis;

    document.getElementById("prevFileName").textContent = file.name;
    document.getElementById("prevMonthsSummary").textContent =
      `Месяцы в файле: ${months.map((m) => `${m.label} (${m.count})`).join(" • ") || "не определены"}`;

    const originBadge = document.getElementById("prevDateOriginBadge");
    if (dateOrigin === "filename") {
      originBadge.className = "pill pill-ok";
      originBadge.textContent = "✓ Дата распознана из имени файла";
    } else {
      originBadge.className = "pill pill-error";
      originBadge.textContent = "⚠ В имени нет даты — взята дата файла";
    }

    document.getElementById("prevKpiStrip").innerHTML = `
      <div class="admin-kpi-mini"><div class="ak-lbl">Всего событий</div><div class="ak-val" style="color:var(--primary)">${k.totalEvents}</div></div>
      <div class="admin-kpi-mini"><div class="ak-lbl">Студенто-экзаменов</div><div class="ak-val">${k.totalStudents.toLocaleString("ru-RU")}</div></div>
      <div class="admin-kpi-mini"><div class="ak-lbl">Критических конфл.</div><div class="ak-val" style="color:${k.criticalGroupsCount ? "var(--danger)" : "var(--ok)"}">${k.criticalGroupsCount}</div></div>
      <div class="admin-kpi-mini"><div class="ak-lbl">Без проктора (офл.)</div><div class="ak-val" style="color:${k.missingProctorCount ? "var(--warn)" : "var(--ok)"}">${k.missingProctorCount}</div></div>
      <div class="admin-kpi-mini"><div class="ak-lbl">Ошибка формы</div><div class="ak-val" style="color:${k.formatErrorCount ? "var(--warn)" : "var(--ok)"}">${k.formatErrorCount}</div></div>
    `;

    document.getElementById("prevExportDateInput").value = exportDateDisplay;
    document.getElementById("prevCommitMsgInput").value =
      `Обновление расписания от ${exportDateDisplay} (${k.totalEvents} событий) — ${file.name}`;

    box.hidden = false;
  }

  function buildStagedJsContent() {
    const s = state.staged;
    const exportDateDisplay = document.getElementById("prevExportDateInput").value.trim() || s.exportDateDisplay;
    return E.serializeBaselineJs({
      sourceName: s.file.name,
      exportDateDisplay,
      exportDateIso: s.exportDateIso,
      publishedAt: new Date().toISOString(),
      title: s.parsed.meta.title,
      headers: s.parsed.headers,
      rows: s.parsed.rawRows
    });
  }

  // ---------- GitHub Publish & Pages Build Tracker ----------
  async function fetchCurrentFileSha(cfg) {
    try {
      const info = await ghApi(
        `/repos/${encodeURIComponent(cfg.owner)}/${encodeURIComponent(cfg.repo)}/contents/${cfg.path}?ref=${encodeURIComponent(cfg.branch)}`
      );
      return info && info.sha ? info.sha : null;
    } catch (err) {
      if (err.status === 404) return null;
      throw err;
    }
  }

  async function commitDataFile(jsContent, commitMessage) {
    const cfg = getRepoConfig();
    const currentSha = await fetchCurrentFileSha(cfg);

    const body = {
      message: commitMessage,
      content: utf8ToBase64(jsContent),
      branch: cfg.branch
    };
    if (currentSha) body.sha = currentSha;

    return ghApi(`/repos/${encodeURIComponent(cfg.owner)}/${encodeURIComponent(cfg.repo)}/contents/${cfg.path}`, {
      method: "PUT",
      body
    });
  }

  function showStatusBanner(html, type) {
    const banner = document.getElementById("publishStatusBanner");
    banner.className = `admin-status-banner ${type || ""}`;
    banner.innerHTML = html;
    banner.hidden = false;
  }

  function startPagesDeployPolling(commitSha) {
    if (state.pagesPollTimer) clearInterval(state.pagesPollTimer);
    const cfg = getRepoConfig();
    let attempts = 0;

    const checkOnce = async () => {
      attempts++;
      try {
        const build = await ghApi(`/repos/${encodeURIComponent(cfg.owner)}/${encodeURIComponent(cfg.repo)}/pages/builds/latest`);
        if (build && build.commit === commitSha && build.status === "built") {
          clearInterval(state.pagesPollTimer);
          state.pagesPollTimer = null;
          showStatusBanner(
            `<span>✅ Новая выгрузка опубликована на GitHub Pages и уже видна всем пользователям!</span>
             <a href="./index.html" class="btn btn-primary btn-sm">Открыть обновленный дашборд →</a>`,
            "ok"
          );
          return;
        }
        if (build && build.commit === commitSha && build.status === "errored") {
          clearInterval(state.pagesPollTimer);
          state.pagesPollTimer = null;
          showStatusBanner(`<span>❌ Ошибка сборки GitHub Pages: ${esc(build.error && build.error.message || "см. вкладку Actions")}</span>`, "err");
          return;
        }
      } catch (_) {
        // Token may not have Pages read scope — stop silently after a few tries with friendly message
        if (attempts >= 2) {
          clearInterval(state.pagesPollTimer);
          state.pagesPollTimer = null;
          showStatusBanner(
            `<span>✅ Коммит <code>${esc(commitSha.slice(0, 7))}</code> успешно отправлен в GitHub! Страница GitHub Pages обновится автоматически через ~30–60 секунд.</span>
             <a href="./index.html" class="btn btn-secondary btn-sm">Перейти к дашборду →</a>`,
            "ok"
          );
          return;
        }
      }

      if (attempts >= 24) {
        clearInterval(state.pagesPollTimer);
        state.pagesPollTimer = null;
        showStatusBanner(
          `<span>✅ Коммит <code>${esc(commitSha.slice(0, 7))}</code> отправлен. Проверьте обновление на основной странице дашборда.</span>
           <a href="./index.html" class="btn btn-secondary btn-sm">Открыть дашборд →</a>`,
          "ok"
        );
      }
    };

    state.pagesPollTimer = setInterval(checkOnce, 5000);
    setTimeout(checkOnce, 4000);
  }

  async function publishStaged() {
    if (!state.staged) return;
    if (!getToken()) {
      showToast("Сначала введите GitHub Personal Access Token в блоке 1.", "danger");
      document.getElementById("ghTokenInput").focus();
      return;
    }

    const btn = document.getElementById("btnPublishNow");
    btn.disabled = true;
    btn.textContent = "⏳ Публикация в GitHub...";

    try {
      if (!state.hasWriteAccess) {
        const ok = await verifyAuth(true);
        if (!ok) throw new Error("Токен не имеет прав записи в репозиторий (Contents: Read and write).");
      }

      const jsContent = buildStagedJsContent();
      const msg =
        document.getElementById("prevCommitMsgInput").value.trim() ||
        `Обновление расписания от ${state.staged.exportDateDisplay}`;

      const res = await commitDataFile(jsContent, msg);
      const newSha = (res && res.commit && res.commit.sha) || "";

      showStatusBanner(
        `<span>⏳ Коммит <code>${esc(newSha.slice(0, 7))}</code> записан в репозиторий! GitHub Pages обновляет онлайн-страницу (~30–60 сек)...</span>`,
        ""
      );
      showToast("Выгрузка успешно отправлена в GitHub!", "ok");

      state.staged = null;
      renderPreview();
      await loadHistory();
      if (newSha) startPagesDeployPolling(newSha);
    } catch (err) {
      console.error(err);
      showStatusBanner(`<span>❌ Не удалось опубликовать: ${esc(err.message)}</span>`, "err");
      showToast(`Ошибка публикации: ${err.message}`, "danger");
    } finally {
      btn.disabled = false;
      btn.textContent = "🚀 Опубликовать для всех пользователей";
    }
  }

  function downloadStagedJs() {
    if (!state.staged) return;
    const jsContent = buildStagedJsContent();
    const blob = new Blob([jsContent], { type: "application/javascript;charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "baseline-data.js";
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    showToast("Файл baseline-data.js скачан.", "ok");
  }

  // ---------- History & Rollback ----------
  async function loadHistory() {
    const box = document.getElementById("historyContainer");
    box.innerHTML = `<div class="empty-state">Загрузка истории из GitHub...</div>`;
    try {
      const cfg = getRepoConfig();
      const commits = await ghApi(
        `/repos/${encodeURIComponent(cfg.owner)}/${encodeURIComponent(cfg.repo)}/commits?path=${encodeURIComponent(cfg.path)}&sha=${encodeURIComponent(cfg.branch)}&per_page=20`
      );
      state.commits = Array.isArray(commits) ? commits : [];
      renderHistory();
    } catch (err) {
      box.innerHTML = `<div class="empty-state">Не удалось загрузить историю: ${esc(err.message)}</div>`;
    }
  }

  function renderHistory() {
    const box = document.getElementById("historyContainer");
    if (!state.commits.length) {
      box.innerHTML = `<div class="empty-state">История публикаций пока пуста.</div>`;
      return;
    }

    box.innerHTML = `<div class="history-list">${state.commits
      .map((c, idx) => {
        const isCurrent = idx === 0;
        const sha = c.sha || "";
        const shortSha = sha.slice(0, 7);
        const msg = (c.commit && c.commit.message) || "Обновление данных";
        const author = (c.commit && c.commit.author && c.commit.author.name) || (c.author && c.author.login) || "—";
        const dtStr = c.commit && c.commit.author && c.commit.author.date
          ? new Date(c.commit.author.date).toLocaleString("ru-RU")
          : "—";

        return `
          <div class="history-item ${isCurrent ? "is-current" : ""}">
            <div class="history-main">
              <div class="history-msg">
                ${isCurrent ? `<span class="pill pill-ok" style="margin-right:6px">Актуальная</span>` : ""}
                ${esc(msg.split("\n")[0])}
              </div>
              <div class="history-meta">
                <span>🕒 ${esc(dtStr)}</span>
                <span>👤 ${esc(author)}</span>
                <a href="${esc(c.html_url || "#")}" target="_blank" rel="noopener" style="color:var(--primary);text-decoration:none"><code>${esc(shortSha)}</code></a>
              </div>
            </div>
            <div class="history-actions">
              <button type="button" class="btn btn-secondary btn-sm" data-hist-preview="${esc(sha)}">👁 Срез</button>
              ${!isCurrent ? `<button type="button" class="btn btn-warn btn-sm" data-hist-rollback="${esc(sha)}" ${!state.hasWriteAccess ? 'title="Введите токен с правами записи для отката"' : ""}>↺ Откатить</button>` : ""}
            </div>
          </div>
        `;
      })
      .join("")}</div>`;

    box.querySelectorAll("[data-hist-preview]").forEach((btn) => {
      btn.addEventListener("click", () => previewCommitDataset(btn.dataset.histPreview));
    });
    box.querySelectorAll("[data-hist-rollback]").forEach((btn) => {
      btn.addEventListener("click", () => rollbackToCommit(btn.dataset.histRollback));
    });
  }

  async function fetchFileTextAtRef(sha) {
    const cfg = getRepoConfig();
    const info = await ghApi(
      `/repos/${encodeURIComponent(cfg.owner)}/${encodeURIComponent(cfg.repo)}/contents/${cfg.path}?ref=${encodeURIComponent(sha)}`
    );
    if (info && info.content) {
      return base64ToUtf8(info.content);
    }
    // Fallback for files > 1 MB via Git Blobs API
    if (info && info.sha) {
      const blob = await ghApi(
        `/repos/${encodeURIComponent(cfg.owner)}/${encodeURIComponent(cfg.repo)}/git/blobs/${encodeURIComponent(info.sha)}`
      );
      if (blob && blob.content) return base64ToUtf8(blob.content);
    }
    throw new Error("Не удалось получить содержимое файла из GitHub.");
  }

  async function previewCommitDataset(sha) {
    const modal = document.getElementById("historyModal");
    document.getElementById("histModalTitle").textContent = `Срез версии ${sha.slice(0, 7)}`;
    document.getElementById("histModalSub").textContent = "Загрузка содержимого файла из GitHub...";
    document.getElementById("histModalBody").innerHTML = `<div class="empty-state">Загрузка...</div>`;
    document.getElementById("histModalFooter").innerHTML = "";
    modal.hidden = false;

    try {
      const jsText = await fetchFileTextAtRef(sha);
      const dataObj = E.deserializeBaselineJs(jsText);
      const parsed = E.parseBaseline(dataObj);
      const months = E.extractAvailableMonths(parsed.events);
      const analysis = E.analyzeSchedule(parsed.events, { includeOnlineProctor: false });
      const k = analysis.kpis;
      const isCurrent = state.commits[0] && state.commits[0].sha === sha;

      document.getElementById("histModalSub").textContent = dataObj.sourceName || "Выгрузка";
      document.getElementById("histModalBody").innerHTML = `
        <div class="detail-grid">
          <div class="detail-item"><div class="detail-label">Дата выгрузки</div><div class="detail-value">${esc(dataObj.exportDateDisplay || "Не указана")}</div></div>
          <div class="detail-item"><div class="detail-label">Всего событий / студ.</div><div class="detail-value">${k.totalEvents} экз. • ${k.totalStudents.toLocaleString("ru-RU")} студ.</div></div>
          <div class="detail-item"><div class="detail-label">Критические конфликты</div><div class="detail-value">${k.criticalGroupsCount} (Прокт: ${k.proctorConflictCount}, Самопр: ${k.selfProctoringCount}, Ауд: ${k.roomConflictCount})</div></div>
          <div class="detail-item"><div class="detail-label">Без проктора / Ошибка формы</div><div class="detail-value">${k.missingProctorCount} / ${k.formatErrorCount}</div></div>
          <div class="detail-item full"><div class="detail-label">Месяцы в выгрузке</div><div class="detail-value">${esc(months.map((m) => `${m.label} (${m.count})`).join(", ") || "—")}</div></div>
        </div>
      `;

      document.getElementById("histModalFooter").innerHTML = !isCurrent
        ? `<button type="button" class="btn btn-warn btn-sm" id="btnModalDoRollback">↺ Откатить сайт к этой версии</button>`
        : `<span class="pill pill-ok">Это текущая опубликованная версия</span>`;

      const rbBtn = document.getElementById("btnModalDoRollback");
      if (rbBtn) {
        rbBtn.addEventListener("click", () => {
          modal.hidden = true;
          rollbackToCommit(sha, jsText, dataObj);
        });
      }
    } catch (err) {
      document.getElementById("histModalBody").innerHTML = `<div class="empty-state">Ошибка чтения среза: ${esc(err.message)}</div>`;
    }
  }

  async function rollbackToCommit(sha, preloadedText, preloadedObj) {
    if (!getToken()) {
      showToast("Для отката введите GitHub Token с правами записи в блоке 1.", "danger");
      document.getElementById("ghTokenInput").focus();
      return;
    }

    const okConfirm = window.confirm(
      `Откатить общую выгрузку дашборда к версии ${sha.slice(0, 7)}?\nБудет создан новый коммит восстановления, и через ~1 минуту все пользователи увидят эту версию.`
    );
    if (!okConfirm) return;

    try {
      if (!state.hasWriteAccess) {
        const ok = await verifyAuth(true);
        if (!ok) throw new Error("Токен не имеет прав записи в репозиторий.");
      }

      showStatusBanner(`<span>⏳ Выполняется откат к версии <code>${esc(sha.slice(0, 7))}</code>...</span>`, "");
      const jsText = preloadedText || (await fetchFileTextAtRef(sha));
      let dataObj = preloadedObj;
      if (!dataObj) {
        try { dataObj = E.deserializeBaselineJs(jsText); } catch (_) {}
      }

      const label = dataObj && dataObj.exportDateDisplay ? ` от ${dataObj.exportDateDisplay}` : "";
      const commitMsg = `Откат расписания к версии ${sha.slice(0, 7)}${label}`;
      const res = await commitDataFile(jsText, commitMsg);
      const newSha = (res && res.commit && res.commit.sha) || "";

      showStatusBanner(
        `<span>⏳ Откат выполнен (коммит <code>${esc(newSha.slice(0, 7))}</code>). GitHub Pages обновляет сайт...</span>`,
        ""
      );
      showToast("Откат успешно выполнен!", "ok");
      await loadHistory();
      if (newSha) startPagesDeployPolling(newSha);
    } catch (err) {
      console.error(err);
      showStatusBanner(`<span>❌ Ошибка отката: ${esc(err.message)}</span>`, "err");
      showToast(`Ошибка отката: ${err.message}`, "danger");
    }
  }

  // ---------- Theme & Init ----------
  function applyTheme(theme) {
    document.documentElement.setAttribute("data-theme", theme);
    document.getElementById("btnThemeToggle").textContent = theme === "dark" ? "☀️" : "🌙";
    try { localStorage.setItem("aogu_exam_theme", theme); } catch (_) {}
  }

  function init() {
    applyTheme(localStorage.getItem("aogu_exam_theme") || "light");

    document.getElementById("btnThemeToggle").addEventListener("click", () => {
      const cur = document.documentElement.getAttribute("data-theme");
      applyTheme(cur === "dark" ? "light" : "dark");
    });

    // Restore saved repo config if any
    try {
      const savedRepo = JSON.parse(localStorage.getItem(STORAGE_REPO_KEY) || "null");
      if (savedRepo) {
        if (savedRepo.owner) document.getElementById("ghOwner").value = savedRepo.owner;
        if (savedRepo.repo) document.getElementById("ghRepo").value = savedRepo.repo;
        if (savedRepo.branch) document.getElementById("ghBranch").value = savedRepo.branch;
        if (savedRepo.path) document.getElementById("ghPath").value = savedRepo.path;
      }
    } catch (_) {}
    saveRepoConfig();

    ["ghOwner", "ghRepo", "ghBranch", "ghPath"].forEach((id) => {
      document.getElementById(id).addEventListener("change", () => {
        saveRepoConfig();
        loadHistory();
      });
    });

    // Restore saved token if any
    const savedToken = localStorage.getItem(STORAGE_TOKEN_KEY) || "";
    if (savedToken) {
      document.getElementById("ghTokenInput").value = savedToken;
      verifyAuth(true);
    }

    document.getElementById("btnToggleTokenVis").addEventListener("click", () => {
      const inp = document.getElementById("ghTokenInput");
      inp.type = inp.type === "password" ? "text" : "password";
    });

    document.getElementById("btnCheckAuth").addEventListener("click", () => verifyAuth(false));

    document.getElementById("btnForgetToken").addEventListener("click", () => {
      document.getElementById("ghTokenInput").value = "";
      try { localStorage.removeItem(STORAGE_TOKEN_KEY); } catch (_) {}
      state.hasWriteAccess = false;
      state.authenticatedUser = "";
      const pill = document.getElementById("authStatusPill");
      pill.className = "pill pill-muted";
      pill.textContent = "Токен удален";
      renderHistory();
      showToast("Токен удален из памяти браузера.", "ok");
    });

    // Dropzone & file input
    const dz = document.getElementById("adminDropzone");
    const fileInput = document.getElementById("adminExcelInput");

    fileInput.addEventListener("change", (e) => {
      if (e.target.files && e.target.files[0]) {
        handleAdminFile(e.target.files[0]);
        fileInput.value = "";
      }
    });

    dz.addEventListener("dragover", (e) => {
      e.preventDefault();
      dz.classList.add("drag-over");
    });
    dz.addEventListener("dragleave", () => dz.classList.remove("drag-over"));
    dz.addEventListener("drop", (e) => {
      e.preventDefault();
      dz.classList.remove("drag-over");
      if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0]) {
        handleAdminFile(e.dataTransfer.files[0]);
      }
    });

    document.getElementById("btnPublishNow").addEventListener("click", publishStaged);
    document.getElementById("btnDownloadJs").addEventListener("click", downloadStagedJs);
    document.getElementById("btnCancelPreview").addEventListener("click", () => {
      state.staged = null;
      renderPreview();
    });

    document.getElementById("btnRefreshHistory").addEventListener("click", loadHistory);

    // Modal closing
    document.getElementById("histModalClose").addEventListener("click", () => {
      document.getElementById("historyModal").hidden = true;
    });
    document.getElementById("historyModal").addEventListener("click", (e) => {
      if (e.target.id === "historyModal") e.target.hidden = true;
    });
    document.addEventListener("keydown", (e) => {
      if (e.key === "Escape") document.getElementById("historyModal").hidden = true;
    });

    // Load commit history immediately (works publicly even before entering PAT)
    loadHistory();
  }

  document.addEventListener("DOMContentLoaded", init);
})();
