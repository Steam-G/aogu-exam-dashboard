(function () {
  "use strict";

  const E = window.ExamEngine;

  // ---------- Application State ----------
  const state = {
    meta: null,
    rawEvents: [],
    allMonths: [],
    selectedMonth: "", // "YYYY-MM" or "__ALL__"
    isCustomFile: false,
    includeOnlineProctor: false,
    checkRoomDisciplineConflict: false,
    analysis: null,
    filteredEvents: [],

    activeTab: "calendar",
    overviewIssueTab: "proctorConflicts",

    // Calendar state
    calYear: 2026,
    calMonth: 12, // 1..12
    calHighlightMode: "filters", // "filters" | "status"
    calSelectedDate: "",
    calInspectorScope: "filtered", // "filtered" | "all"

    // Rooms matrix state
    roomsMode: "day", // "day" | "period"
    roomsSelectedDate: "",
    roomsBuildingFilter: "",

    // Staff state
    staffSubTab: "proctors", // "proctors" | "examiners" | "dual"
    staffSearch: "",
    staffSort: "conflicts", // "conflicts" | "slots" | "students" | "name"

    // Registry state
    regSortCol: "dateIso",
    regSortDir: "asc",
    regPage: 1,
    regPageSize: 50,
    regCompact: false,

    // Print tab state
    printPageBreak: "none", // "none" | "day" | "building"
    printCollapseStreams: true,

    // Global filters
    filters: {
      search: "",
      dateFrom: "",
      dateTo: "",
      examiner: "",
      proctor: "",
      discipline: "",
      program: "",
      department: "",
      buildings: [],
      rooms: [],
      course: "",
      language: "",
      format: "",
      status: ""
    }
  };

  const combos = {};

  // ---------- Helpers ----------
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
    }, 3600);
  }

  function hasActiveFilters() {
    return Object.values(state.filters).some((v) => (Array.isArray(v) ? v.length > 0 : v !== ""));
  }

  function setFilter(key, value, opts) {
    if (Array.isArray(state.filters[key])) {
      state.filters[key] = Array.isArray(value) ? [...value] : value ? [value] : [];
    } else {
      state.filters[key] = value || "";
    }
    state.regPage = 1;
    if (key === "buildings") {
      refreshRoomComboItems();
    }
    syncFilterControls();
    recomputeFiltered(opts && opts.autoAdjustCalendar);
    renderAll();
  }

  function clearAllFilters() {
    Object.keys(state.filters).forEach((k) => {
      state.filters[k] = Array.isArray(state.filters[k]) ? [] : "";
    });
    state.regPage = 1;
    refreshRoomComboItems();
    syncFilterControls();
    recomputeFiltered(false);
    renderAll();
  }

  function switchTab(tabName) {
    state.activeTab = tabName;
    document.querySelectorAll(".tab-btn").forEach((b) => {
      const isActive = b.dataset.tab === tabName;
      b.classList.toggle("active", isActive);
      b.setAttribute("aria-selected", isActive ? "true" : "false");
    });
    document.querySelectorAll(".tab-panel").forEach((p) => {
      p.classList.toggle("active", p.id === `panel-${tabName}`);
    });
    renderActiveTab();
  }

  function jumpToCalendarDate(dateIso) {
    if (dateIso) {
      const parts = dateIso.split("-");
      if (parts.length === 3) {
        state.calYear = parseInt(parts[0], 10);
        state.calMonth = parseInt(parts[1], 10);
      }
      state.calSelectedDate = dateIso;
    }
    switchTab("calendar");
  }

  function jumpToRoomsDate(dateIso, building) {
    if (dateIso) state.roomsSelectedDate = dateIso;
    if (building !== undefined) state.roomsBuildingFilter = building;
    state.roomsMode = "day";
    switchTab("rooms");
  }

  function jumpToCalendarWithFilter(filterKey, filterVal) {
    Object.keys(state.filters).forEach((k) => (state.filters[k] = ""));
    state.filters[filterKey] = filterVal;
    state.regPage = 1;
    syncFilterControls();
    recomputeFiltered(true);
    switchTab("calendar");
    renderHeaderAndBadges();
  }

  // ---------- Searchable Combobox Component ----------
  function createCombobox(containerId, filterKey, placeholder, specialTopOption) {
    const root = document.getElementById(containerId);
    root.innerHTML = `
      <div class="combo-input-wrap">
        <input type="text" class="combo-input" placeholder="${esc(placeholder)}" autocomplete="off" />
        <span class="combo-caret">▾</span>
        <button type="button" class="combo-clear" hidden title="Сбросить">×</button>
      </div>
      <div class="combo-menu"></div>
    `;

    const input = root.querySelector(".combo-input");
    const clearBtn = root.querySelector(".combo-clear");
    const caret = root.querySelector(".combo-caret");
    const menu = root.querySelector(".combo-menu");

    let items = [];
    let isOpen = false;

    function getLabel(val) {
      if (!val) return "";
      if (specialTopOption && val === specialTopOption.value) return specialTopOption.label;
      return val;
    }

    function renderMenu(query) {
      const q = (query || "").trim().toLowerCase();
      let html = "";
      let shown = 0;

      if (specialTopOption && (!q || specialTopOption.label.toLowerCase().includes(q))) {
        const sel = state.filters[filterKey] === specialTopOption.value ? "selected" : "";
        html += `<div class="combo-opt special ${sel}" data-val="${esc(specialTopOption.value)}">${esc(specialTopOption.label)}</div>`;
        shown++;
      }

      for (let i = 0; i < items.length; i++) {
        const it = items[i];
        if (q && !it.toLowerCase().includes(q)) continue;
        const sel = state.filters[filterKey] === it ? "selected" : "";
        html += `<div class="combo-opt ${sel}" data-val="${esc(it)}">${esc(it)}</div>`;
        shown++;
        if (shown > 160) break;
      }

      if (!shown) {
        html = `<div class="combo-empty">Ничего не найдено</div>`;
      }
      menu.innerHTML = html;
    }

    function open() {
      // Close other combos
      Object.values(combos).forEach((c) => {
        if (c !== api) c.close();
      });
      isOpen = true;
      root.classList.add("open");
      renderMenu("");
    }

    function close() {
      if (!isOpen) return;
      isOpen = false;
      root.classList.remove("open");
      syncValue();
    }

    function syncValue() {
      const val = state.filters[filterKey];
      input.value = getLabel(val);
      input.classList.toggle("has-value", Boolean(val));
      clearBtn.hidden = !val;
      caret.hidden = Boolean(val);
    }

    input.addEventListener("focus", () => {
      open();
      input.select();
    });

    input.addEventListener("input", () => {
      if (!isOpen) open();
      renderMenu(input.value);
    });

    input.addEventListener("keydown", (e) => {
      if (e.key === "Escape") {
        close();
        input.blur();
      } else if (e.key === "Enter") {
        const first = menu.querySelector(".combo-opt");
        if (first) {
          e.preventDefault();
          setFilter(filterKey, first.dataset.val, { autoAdjustCalendar: true });
          close();
          input.blur();
        }
      }
    });

    menu.addEventListener("mousedown", (e) => {
      const opt = e.target.closest(".combo-opt");
      if (!opt) return;
      e.preventDefault();
      setFilter(filterKey, opt.dataset.val, { autoAdjustCalendar: true });
      close();
    });

    clearBtn.addEventListener("click", (e) => {
      e.stopPropagation();
      setFilter(filterKey, "", { autoAdjustCalendar: false });
      close();
    });

    const api = {
      setItems(list) {
        items = list || [];
        syncValue();
      },
      syncValue,
      close
    };
    return api;
  }

  // ---------- Multi-Select Searchable Combobox Component ----------
  function createMultiCombobox(containerId, filterKey, emptyAllLabel) {
    const root = document.getElementById(containerId);
    root.innerHTML = `
      <div class="combo-input-wrap">
        <input type="text" class="combo-input" readonly placeholder="${esc(emptyAllLabel)}" />
        <span class="combo-caret">▾</span>
        <button type="button" class="combo-clear" hidden title="Очистить выбор">×</button>
      </div>
      <div class="combo-menu">
        <div class="combo-multi-toolbar">
          <input type="text" class="combo-multi-search" placeholder="Быстрый поиск..." autocomplete="off" />
          <div class="combo-multi-actions">
            <button type="button" class="btn-link" data-multi-all>Выбрать все</button>
            <button type="button" class="btn-link" data-multi-none>Сбросить</button>
          </div>
        </div>
        <div class="combo-multi-list"></div>
      </div>
    `;

    const input = root.querySelector(".combo-input");
    const clearBtn = root.querySelector(".combo-clear");
    const caret = root.querySelector(".combo-caret");
    const menu = root.querySelector(".combo-menu");
    const searchInput = root.querySelector(".combo-multi-search");
    const listBox = root.querySelector(".combo-multi-list");

    let items = [];
    let isOpen = false;

    function getSelected() {
      return Array.isArray(state.filters[filterKey]) ? state.filters[filterKey] : [];
    }

    function renderMenuList() {
      const q = (searchInput.value || "").trim().toLowerCase();
      const selectedSet = new Set(getSelected());
      let html = "";
      let shown = 0;

      for (let i = 0; i < items.length; i++) {
        const it = items[i];
        if (q && !it.toLowerCase().includes(q)) continue;
        const checked = selectedSet.has(it);
        html += `
          <label class="combo-check-opt ${checked ? "is-checked" : ""}">
            <input type="checkbox" value="${esc(it)}" ${checked ? "checked" : ""} />
            <span>${esc(it)}</span>
          </label>
        `;
        shown++;
      }

      if (!shown) {
        html = `<div class="combo-empty">Ничего не найдено</div>`;
      }
      listBox.innerHTML = html;
    }

    function open() {
      Object.values(combos).forEach((c) => {
        if (c !== api) c.close();
      });
      isOpen = true;
      root.classList.add("open");
      searchInput.value = "";
      renderMenuList();
      setTimeout(() => searchInput.focus(), 10);
    }

    function close() {
      if (!isOpen) return;
      isOpen = false;
      root.classList.remove("open");
      syncValue();
    }

    function syncValue() {
      const sel = getSelected();
      if (sel.length === 0) {
        input.value = "";
      } else if (sel.length === 1) {
        input.value = sel[0];
      } else {
        input.value = `Выбрано: ${sel.length}`;
      }
      input.classList.toggle("has-value", sel.length > 0);
      clearBtn.hidden = sel.length === 0;
      caret.hidden = sel.length > 0;
      if (isOpen) renderMenuList();
    }

    input.addEventListener("click", (e) => {
      e.stopPropagation();
      if (isOpen) close();
      else open();
    });

    searchInput.addEventListener("input", () => renderMenuList());
    searchInput.addEventListener("keydown", (e) => {
      if (e.key === "Escape") close();
    });

    listBox.addEventListener("change", (e) => {
      const cb = e.target;
      if (!cb || cb.type !== "checkbox") return;
      const val = cb.value;
      const cur = new Set(getSelected());
      if (cb.checked) cur.add(val);
      else cur.delete(val);
      setFilter(filterKey, items.filter((it) => cur.has(it)), { autoAdjustCalendar: true });
    });

    menu.querySelector("[data-multi-all]").addEventListener("click", () => {
      const q = (searchInput.value || "").trim().toLowerCase();
      const visible = q ? items.filter((it) => it.toLowerCase().includes(q)) : items;
      const merged = new Set([...getSelected(), ...visible]);
      setFilter(filterKey, items.filter((it) => merged.has(it)), { autoAdjustCalendar: true });
    });

    menu.querySelector("[data-multi-none]").addEventListener("click", () => {
      setFilter(filterKey, [], { autoAdjustCalendar: false });
    });

    clearBtn.addEventListener("click", (e) => {
      e.stopPropagation();
      setFilter(filterKey, [], { autoAdjustCalendar: false });
      close();
    });

    const api = {
      setItems(list) {
        items = list || [];
        syncValue();
      },
      syncValue,
      close
    };
    return api;
  }

  // Close open combobox on outside click
  document.addEventListener("click", (e) => {
    if (!e.target.closest(".combo-box")) {
      Object.values(combos).forEach((c) => c.close());
    }
  });

  // ---------- Data Loading & Global Period Analysis ----------
  function pickDefaultMonth(months) {
    if (!months || !months.length) return "__ALL__";
    // Prefer December (month === 12), latest year if multiple
    const decembers = months.filter((m) => m.month === 12);
    if (decembers.length) return decembers[decembers.length - 1].key;
    // Otherwise pick the busiest month in the uploaded file
    const busiest = [...months].sort((a, b) => b.count - a.count)[0];
    return busiest ? busiest.key : "__ALL__";
  }

  function getPeriodEvents() {
    if (!state.selectedMonth || state.selectedMonth === "__ALL__") {
      return state.rawEvents;
    }
    return state.rawEvents.filter((e) => e.monthKey === state.selectedMonth);
  }

  function getPeriodLabel() {
    if (!state.selectedMonth || state.selectedMonth === "__ALL__") return "Все месяцы";
    const found = state.allMonths.find((m) => m.key === state.selectedMonth);
    return found ? found.label : state.selectedMonth;
  }

  function setPeriod(monthKey, keepDateRange) {
    state.selectedMonth = monthKey || "__ALL__";
    state.regPage = 1;
    state.roomsBuildingFilter = "";
    if (!keepDateRange) {
      state.filters.dateFrom = "";
      state.filters.dateTo = "";
    }

    runAnalysis();
    populateFilterOptions();

    // Clear any active filters whose values are no longer present in the new period
    const f = state.analysis.facets;
    if (state.filters.department && !f.departments.includes(state.filters.department)) state.filters.department = "";
    if (state.filters.discipline && !f.disciplines.includes(state.filters.discipline)) state.filters.discipline = "";
    if (state.filters.examiner && !f.examiners.includes(state.filters.examiner)) state.filters.examiner = "";
    if (state.filters.proctor && state.filters.proctor !== "__NONE__" && !f.proctors.includes(state.filters.proctor)) state.filters.proctor = "";
    if (state.filters.program && !f.programs.includes(state.filters.program)) state.filters.program = "";
    if (state.filters.buildings.length) {
      state.filters.buildings = state.filters.buildings.filter((b) => f.buildings.includes(b));
    }
    refreshRoomComboItems();
    if (state.filters.course && !f.courses.includes(state.filters.course)) state.filters.course = "";
    if (state.filters.language && !f.languages.includes(state.filters.language)) state.filters.language = "";

    syncFilterControls();
    syncCalendarAndRoomsToPeriod();
    recomputeFiltered(true);
    renderAll();
  }

  function syncCalendarAndRoomsToPeriod() {
    const months = state.analysis.facets.months;
    if (state.selectedMonth && state.selectedMonth !== "__ALL__") {
      const mObj = state.allMonths.find((m) => m.key === state.selectedMonth);
      if (mObj) {
        state.calYear = mObj.year;
        state.calMonth = mObj.month;
      }
      const firstEv = state.analysis.events[0];
      state.calSelectedDate = firstEv ? firstEv.dateIso : "";
    } else if (months.length) {
      const target = months.find((m) => m.month === 12) || [...months].sort((a, b) => b.count - a.count)[0];
      state.calYear = target.year;
      state.calMonth = target.month;
      const firstInMonth = state.analysis.events.find((e) => e.monthKey === target.key);
      state.calSelectedDate = firstInMonth ? firstInMonth.dateIso : state.analysis.facets.dates[0] || "";
    } else {
      state.calSelectedDate = "";
    }
    state.roomsSelectedDate = state.calSelectedDate || state.analysis.facets.dates[0] || "";
  }

  function loadDataset(parsed, isCustom) {
    state.meta = parsed.meta;
    state.rawEvents = parsed.events;
    state.allMonths = E.extractAvailableMonths(state.rawEvents);
    state.selectedMonth = pickDefaultMonth(state.allMonths);
    state.isCustomFile = Boolean(isCustom);
    document.getElementById("btnResetBaseline").hidden = !state.isCustomFile;

    // Reset filters on new file load
    Object.keys(state.filters).forEach((k) => {
      state.filters[k] = Array.isArray(state.filters[k]) ? [] : "";
    });
    state.regPage = 1;
    state.roomsBuildingFilter = "";

    runAnalysis();
    populateFilterOptions();
    syncDateRangeBounds();
    syncFilterControls();
    syncCalendarAndRoomsToPeriod();
    recomputeFiltered(false);
    renderAll();
  }

  function runAnalysis() {
    state.analysis = E.analyzeSchedule(getPeriodEvents(), {
      includeOnlineProctor: state.includeOnlineProctor,
      checkRoomDisciplineConflict: state.checkRoomDisciplineConflict
    });
  }

  function recomputeFiltered(autoAdjustCalendar) {
    state.filteredEvents = E.filterEvents(state.analysis.events, state.filters);

    if (autoAdjustCalendar && state.filteredEvents.length > 0) {
      const curMonthKey = `${state.calYear}-${String(state.calMonth).padStart(2, "0")}`;
      const hasInCurMonth = state.filteredEvents.some((e) => e.monthKey === curMonthKey);
      if (!hasInCurMonth) {
        const first = state.filteredEvents.find((e) => e.dateObj);
        if (first) {
          state.calYear = first.dateObj.year;
          state.calMonth = first.dateObj.month;
          state.calSelectedDate = first.dateIso;
        }
      } else if (!state.filteredEvents.some((e) => e.dateIso === state.calSelectedDate)) {
        const firstInMonth = state.filteredEvents.find((e) => e.monthKey === curMonthKey);
        if (firstInMonth) state.calSelectedDate = firstInMonth.dateIso;
      }
    }

    // Ensure roomsSelectedDate is valid if possible
    const availDates = Array.from(new Set(state.filteredEvents.map((e) => e.dateIso).filter(Boolean))).sort();
    if (availDates.length && !availDates.includes(state.roomsSelectedDate)) {
      state.roomsSelectedDate = availDates[0];
    }
  }

  function populateSelect(id, options, defaultLabel) {
    const sel = document.getElementById(id);
    let html = `<option value="">${esc(defaultLabel)}</option>`;
    options.forEach((opt) => {
      html += `<option value="${esc(opt)}">${esc(opt)}</option>`;
    });
    sel.innerHTML = html;
  }

  function getRoomsForSelectedBuildings() {
    if (!state.analysis) return [];
    const selBldgs = state.filters.buildings;
    if (!selBldgs || !selBldgs.length) return state.analysis.facets.rooms;
    const set = new Set();
    state.analysis.events.forEach((ev) => {
      if (selBldgs.includes(ev.building) && ev.room) set.add(ev.room);
    });
    return Array.from(set).sort((a, b) => a.localeCompare(b, "ru"));
  }

  function refreshRoomComboItems() {
    const allowedRooms = getRoomsForSelectedBuildings();
    if (state.filters.rooms.length) {
      state.filters.rooms = state.filters.rooms.filter((r) => allowedRooms.includes(r));
    }
    if (combos.room) combos.room.setItems(allowedRooms);
  }

  function syncDateRangeBounds() {
    const allDates = state.rawEvents.map((e) => e.dateIso).filter(Boolean).sort();
    const minD = allDates[0] || "";
    const maxD = allDates[allDates.length - 1] || "";
    ["fDateFrom", "fDateTo"].forEach((id) => {
      const el = document.getElementById(id);
      if (el) {
        if (minD) el.min = minD;
        else el.removeAttribute("min");
        if (maxD) el.max = maxD;
        else el.removeAttribute("max");
      }
    });
  }

  function populateFilterOptions() {
    const f = state.analysis.facets;
    combos.examiner.setItems(f.examiners);
    combos.proctor.setItems(f.proctors);
    combos.discipline.setItems(f.disciplines);
    combos.program.setItems(f.programs);
    combos.buildings.setItems(f.buildings);
    refreshRoomComboItems();

    populateSelect("fDepartment", f.departments, "Все факультеты / отделы");
    populateSelect("fCourse", f.courses, "Все");
    populateSelect("fLanguage", f.languages, "Все отделения");
  }

  function syncFilterControls() {
    const f = state.filters;
    const searchEl = document.getElementById("fSearch");
    if (searchEl.value !== f.search) searchEl.value = f.search;
    document.getElementById("fSearchClear").hidden = !f.search;

    document.getElementById("fDateFrom").value = f.dateFrom;
    document.getElementById("fDateTo").value = f.dateTo;
    document.getElementById("btnClearDateRange").hidden = !f.dateFrom && !f.dateTo;

    document.getElementById("fDepartment").value = f.department;
    document.getElementById("fCourse").value = f.course;
    document.getElementById("fLanguage").value = f.language;
    document.getElementById("fFormat").value = f.format;
    document.getElementById("fStatus").value = f.status;

    Object.values(combos).forEach((c) => c.syncValue());
  }

  // ---------- Render: Header, Period Bar, Chips & Tab Badges ----------
  function renderPeriodBar() {
    const pillsEl = document.getElementById("globalPeriodPills");
    const metaEl = document.getElementById("globalPeriodMeta");
    const k = state.analysis.kpis;

    // Order months so December (or active default) is easily visible in chronological order, plus "Все месяцы" at the end
    let html = state.allMonths
      .map((m) => {
        const isAct = state.selectedMonth === m.key;
        return `
          <button type="button" class="period-pill ${isAct ? "active" : ""}" data-global-period="${esc(m.key)}">
            <span>${esc(m.label)}</span>
            <span class="period-cnt">${m.count}</span>
          </button>
        `;
      })
      .join("");

    if (state.allMonths.length > 1) {
      const allAct = state.selectedMonth === "__ALL__";
      html += `
        <button type="button" class="period-pill ${allAct ? "active" : ""}" data-global-period="__ALL__">
          <span>Все месяцы</span>
          <span class="period-cnt">${state.rawEvents.length}</span>
        </button>
      `;
    }

    pillsEl.innerHTML = html;

    pillsEl.querySelectorAll("[data-global-period]").forEach((btn) => {
      btn.addEventListener("click", () => {
        if (btn.dataset.globalPeriod !== state.selectedMonth) {
          setPeriod(btn.dataset.globalPeriod);
        }
      });
    });

    metaEl.innerHTML = `
      <span>Активный срез: <strong>${esc(getPeriodLabel())}</strong></span>
      <span class="pill ${k.criticalGroupsCount > 0 ? "pill-critical" : "pill-ok"}">${k.criticalGroupsCount > 0 ? `Конфликтов: ${k.criticalGroupsCount}` : "Конфликтов нет"}</span>
      <span class="pill ${k.missingProctorCount > 0 ? "pill-error" : "pill-ok"}">Без проктора: ${k.missingProctorCount}</span>
    `;
  }

  function renderHeaderAndBadges() {
    const k = state.analysis.kpis;
    const sub = document.getElementById("datasetSubtitle");
    sub.textContent = `${state.meta.sourceName} • ${getPeriodLabel()}: ${k.totalEvents} событий • ${k.totalStudents.toLocaleString("ru-RU")} студенто-экзаменов`;
    sub.title = state.meta.title || "";

    const badge = document.getElementById("exportDateBadge");
    if (badge) {
      if (state.meta.exportDateDisplay) {
        badge.hidden = false;
        badge.classList.toggle("is-local", state.isCustomFile);
        badge.textContent = state.isCustomFile
          ? `🕒 Локальный файл: ${state.meta.exportDateDisplay}`
          : `🕒 Выгрузка: ${state.meta.exportDateDisplay}`;
        badge.title = state.isCustomFile
          ? `Временный локальный предпросмотр файла «${state.meta.sourceName}» (виден только вам)`
          : `Дата и время выгрузки из файла «${state.meta.sourceName}»`;
      } else if (state.isCustomFile) {
        badge.hidden = false;
        badge.classList.add("is-local");
        badge.textContent = "🕒 Локальный предпросмотр";
        badge.title = `Временный просмотр файла «${state.meta.sourceName}»`;
      } else {
        badge.hidden = true;
      }
    }

    renderPeriodBar();

    document.getElementById("onlineNoProctorBadge").textContent = k.onlineMissingProctorCount;
    const roomMultiBadge = document.getElementById("roomMultiDiscBadge");
    if (roomMultiBadge) roomMultiBadge.textContent = k.roomMultiDisciplineCount;
    const roomToggleEl = document.getElementById("toggleRoomConflictCheck");
    if (roomToggleEl) roomToggleEl.checked = state.checkRoomDisciplineConflict;

    const critBadge = document.getElementById("tabBadgeCritical");
    critBadge.textContent = k.criticalGroupsCount;
    critBadge.hidden = k.criticalGroupsCount === 0;

    const filteredDays = new Set(state.filteredEvents.map((e) => e.dateIso).filter(Boolean)).size;
    document.getElementById("tabBadgeDays").textContent = `${filteredDays} дн.`;
    document.getElementById("tabBadgeRegistry").textContent = state.filteredEvents.length;

    // Active filter chips
    const chipLabels = {
      search: "Поиск",
      dateFrom: "Дата с",
      dateTo: "Дата по",
      examiner: "Экзаменатор",
      proctor: "Проктор",
      discipline: "Дисциплина",
      program: "ОП",
      department: "Факультет",
      buildings: "Корпус",
      rooms: "Аудитория",
      course: "Курс",
      language: "Язык",
      format: "Форма",
      status: "Статус"
    };

    const fmtIsoShort = (iso) => {
      const p = String(iso || "").split("-");
      return p.length === 3 ? `${p[2]}.${p[1]}.${p[0]}` : iso;
    };

    const formatValLabel = (kName, v) => {
      if (kName === "dateFrom" || kName === "dateTo") return fmtIsoShort(v);
      if (kName === "proctor" && v === "__NONE__") return "Без проктора";
      if (kName === "format") {
        if (v === "__EMPTY__") return "Не заполнено";
        if (v === "__INVALID__") return "Нестандартная";
        if (v === "__VALID__") return "Корректные";
      }
      if (kName === "status") {
        const opt = document.querySelector(`#fStatus option[value="${CSS.escape(v)}"]`);
        return opt ? opt.textContent.replace(/^—\s*/, "") : v;
      }
      return v;
    };

    const chipsEl = document.getElementById("activeChips");
    const chipItems = [];
    Object.entries(state.filters).forEach(([kName, v]) => {
      if (Array.isArray(v)) {
        v.forEach((item) => chipItems.push({ kName, val: item, label: `${chipLabels[kName]}: ${item}` }));
      } else if (v !== "") {
        chipItems.push({ kName, val: "", label: `${chipLabels[kName]}: ${formatValLabel(kName, v)}` });
      }
    });

    chipsEl.innerHTML = chipItems
      .map(
        (ch) => `
        <span class="chip">
          <span>${esc(ch.label)}</span>
          <button type="button" data-clear-filter="${esc(ch.kName)}" data-clear-val="${esc(ch.val)}" aria-label="Убрать фильтр">×</button>
        </span>`
      )
      .join("");

    const filtStudents = state.filteredEvents.reduce((s, e) => s + e.students, 0);
    document.getElementById("filterSummaryText").innerHTML =
      `Показано: <strong>${state.filteredEvents.length}</strong> из ${state.analysis.events.length} событий • <strong>${filtStudents.toLocaleString("ru-RU")}</strong> студ.`;
    document.getElementById("btnClearFilters").hidden = chipItems.length === 0;
  }

  function renderAll() {
    renderHeaderAndBadges();
    renderActiveTab();
  }

  function renderActiveTab() {
    if (state.activeTab === "overview") renderOverviewTab();
    else if (state.activeTab === "calendar") renderCalendarTab();
    else if (state.activeTab === "rooms") renderRoomsTab();
    else if (state.activeTab === "staff") renderStaffTab();
    else if (state.activeTab === "registry") renderRegistryTab();
    else if (state.activeTab === "print") renderPrintTab();
  }

  // ---------- TAB 1: Overview & Anomaly Control ----------
  function renderOverviewTab() {
    const panel = document.getElementById("panel-overview");
    const k = state.analysis.kpis;
    const g = state.analysis.issueGroups;
    const fe = state.filteredEvents;
    const fStudents = fe.reduce((s, e) => s + e.students, 0);
    const filtering = hasActiveFilters();

    // Department breakdown (respects current filters so charts react!)
    const deptMap = new Map();
    const langMap = new Map();
    const dayMap = new Map();

    fe.forEach((ev) => {
      if (!deptMap.has(ev.department)) deptMap.set(ev.department, { name: ev.department, count: 0, students: 0, crit: 0 });
      const d = deptMap.get(ev.department);
      d.count++;
      d.students += ev.students;
      if (ev.hasCritical) d.crit++;

      if (!langMap.has(ev.language)) langMap.set(ev.language, { name: ev.language, count: 0, students: 0 });
      const l = langMap.get(ev.language);
      l.count++;
      l.students += ev.students;

      if (ev.dateIso) {
        if (!dayMap.has(ev.dateIso)) dayMap.set(ev.dateIso, { iso: ev.dateIso, display: ev.dateDisplay.slice(0, 5), count: 0, students: 0, crit: 0 });
        const dm = dayMap.get(ev.dateIso);
        dm.count++;
        dm.students += ev.students;
        if (ev.hasCritical) dm.crit++;
      }
    });

    const depts = Array.from(deptMap.values()).sort((a, b) => b.count - a.count);
    const maxDept = depts.length ? depts[0].count : 1;
    const langs = Array.from(langMap.values()).sort((a, b) => b.count - a.count);
    const maxLang = langs.length ? langs[0].count : 1;
    const days = Array.from(dayMap.values()).sort((a, b) => a.iso.localeCompare(b.iso));
    const maxDay = days.length ? Math.max(...days.map((d) => d.count)) : 1;

    // Issue tabs counts & tooltips
    const issueTabDefs = [
      {
        id: "proctorConflicts",
        label: "Конфликты прокторов",
        count: g.proctorConflicts.length,
        sev: "critical",
        tooltip: "Один проктор назначен одновременно в 2 или более разные физические аудитории на одну дату и время."
      },
      {
        id: "selfProctoring",
        label: "Самопрокторинг",
        count: g.selfProctoring.length,
        sev: "critical",
        tooltip: "Преподаватель-экзаменатор указан проктором на собственном экзамене. Нахождение экзаменатором в одной аудитории и проктором в другой ошибкой не считается."
      },
      {
        id: "roomConflicts",
        label: "Разные дисц. в 1 ауд.",
        count: g.roomConflicts.length,
        sev: state.checkRoomDisciplineConflict ? "critical" : "warning",
        tooltip: "В одной аудитории в один слот стоят разные дисциплины. Это допустимо для больших аудиторий и малых потоков — учет как ошибки включается переключателем."
      },
      {
        id: "roomProctorMismatches",
        label: "Прокторы при совмещении",
        count: g.roomProctorMismatches.length,
        sev: "warning",
        tooltip: "Потоки одной дисциплины объединены в одной аудитории и слоте, но у них назначены разные прокторы или у части потоков проктор пуст (экзаменаторы не проверяются)."
      },
      {
        id: "missingProctor",
        label: "Без проктора",
        count: g.missingProctor.length,
        sev: "error",
        tooltip: "У экзаменационного потока не заполнен столбец «Проктор». Учет событий «Онлайн» настраивается отдельным переключателем в шапке."
      },
      {
        id: "formatErrors",
        label: "Ошибка формы экзамена",
        count: g.formatErrors.length,
        sev: "error",
        tooltip: "Поле «Форма проведения экзамена» пустое или отличается от допустимых значений («Письменный» или «Тестирование»)."
      }
    ];

    panel.innerHTML = `
      <div class="kpi-grid">
        <div class="kpi-card kpi-primary clickable" data-kpi-status="">
          <div class="kpi-label">${filtering ? "Событий (по фильтру)" : "Всего событий"}</div>
          <div class="kpi-value">${fe.length}</div>
          <div class="kpi-meta">${k.uniqueDisciplines} дисц. • ${k.uniqueDays} дн.</div>
        </div>

        <div class="kpi-card">
          <div class="kpi-label">Студенто-экзаменов</div>
          <div class="kpi-value">${fStudents.toLocaleString("ru-RU")}</div>
          <div class="kpi-meta">Ср. поток: ${fe.length ? Math.round((fStudents / fe.length) * 10) / 10 : 0} чел.</div>
        </div>

        <div class="kpi-card ${k.criticalGroupsCount > 0 ? "kpi-danger" : "kpi-ok"} clickable" data-kpi-status="critical">
          <div class="kpi-label">Критические конфликты</div>
          <div class="kpi-value">${k.criticalGroupsCount}</div>
          <div class="kpi-meta">Прокт: ${k.proctorConflictCount} • Самопр: ${k.selfProctoringCount}${state.checkRoomDisciplineConflict ? ` • Ауд: ${k.roomConflictCount}` : ""}</div>
        </div>

        <div class="kpi-card ${k.missingProctorCount > 0 ? "kpi-warn" : "kpi-ok"} clickable" data-kpi-status="missing_proctor">
          <div class="kpi-label">Не назначен проктор</div>
          <div class="kpi-value">${k.missingProctorCount}</div>
          <div class="kpi-meta">Покрытие: ${k.proctorCoveragePct}% ${!state.includeOnlineProctor && k.onlineMissingProctorCount ? `• Онлайн: ${k.onlineMissingProctorCount}` : ""}</div>
        </div>

        <div class="kpi-card ${k.formatErrorCount > 0 ? "kpi-warn" : "kpi-ok"} clickable" data-kpi-status="format_error">
          <div class="kpi-label">Ошибка формы экзамена</div>
          <div class="kpi-value">${k.formatErrorCount}</div>
          <div class="kpi-meta">Заполнено верно: ${k.formatValidCount} из ${k.totalEvents} (${k.formatCoveragePct}%)</div>
        </div>

        <div class="kpi-card">
          <div class="kpi-label">Ресурсы расписания</div>
          <div class="kpi-value">${k.uniqueRooms} <span style="font-size:14px;font-weight:600;color:var(--text-muted)">ауд.</span></div>
          <div class="kpi-meta">${k.uniqueProctors} прокторов • ${k.uniqueExaminers} экзам.</div>
        </div>
      </div>

      <div class="overview-grid">
        <div class="card">
          <div class="card-header">
            <div>
              <h3 class="card-title">Распределение по факультетам / отделам</h3>
              <div class="card-subtitle">Кликните по строке, чтобы отфильтровать дашборд</div>
            </div>
          </div>
          <div class="bar-list">
            ${depts.length ? depts.map((d) => `
              <div class="bar-item" data-filter-dept="${esc(d.name)}">
                <div class="bar-head">
                  <span class="bar-name" title="${esc(d.name)}">${esc(d.name)}</span>
                  <span class="bar-val"><strong>${d.count}</strong> экз. • ${d.students.toLocaleString("ru-RU")} студ. ${d.crit ? `<span class="pill pill-critical" style="margin-left:4px">${d.crit} конфл.</span>` : ""}</span>
                </div>
                <div class="bar-track">
                  <div class="bar-fill" style="width:${Math.max(4, Math.round((d.count / maxDept) * 100))}%"></div>
                </div>
              </div>
            `).join("") : `<div class="empty-state">Нет данных по текущему фильтру</div>`}
          </div>

          <div class="mini-stats-row">
            ${langs.map((l) => `
              <div class="mini-stat-box" style="cursor:pointer" data-filter-lang="${esc(l.name)}">
                <div class="ms-label">${esc(l.name)}</div>
                <div class="ms-val">${l.count} <span style="font-size:11px;font-weight:500;color:var(--text-muted)">(${l.students} ст.)</span></div>
              </div>
            `).join("")}
          </div>
        </div>

        <div class="card">
          <div class="card-header">
            <div>
              <h3 class="card-title">Динамика экзаменов по датам</h3>
              <div class="card-subtitle">Красные столбцы — дни с критическими конфликтами. Клик открывает день в календаре</div>
            </div>
          </div>
          <div class="daily-bars">
            ${days.length ? days.map((d) => {
              const pct = Math.max(8, Math.round((d.count / maxDay) * 100));
              return `
                <div class="day-bar-col" data-jump-date="${esc(d.iso)}" title="${esc(E.formatDateHuman(d.iso))}: ${d.count} экз., ${d.students} студ.${d.crit ? `, конфликтов: ${d.crit}` : ""}">
                  <div class="day-bar-count">${d.count}</div>
                  <div class="day-bar-rect ${d.crit ? "has-crit" : ""}" style="height:${pct}%"></div>
                  <div class="day-bar-label">${esc(d.display)}</div>
                </div>
              `;
            }).join("") : `<div class="empty-state" style="width:100%">Нет дат по текущему фильтру</div>`}
          </div>

          <div class="mini-stats-row">
            <div class="mini-stat-box">
              <div class="ms-label">Письменный</div>
              <div class="ms-val" style="color:var(--ok)">${state.analysis.events.filter((e) => e.formatCanonical === "Письменный").length}</div>
            </div>
            <div class="mini-stat-box">
              <div class="ms-label">Тестирование</div>
              <div class="ms-val" style="color:var(--info)">${state.analysis.events.filter((e) => e.formatCanonical === "Тестирование").length}</div>
            </div>
            <div class="mini-stat-box">
              <div class="ms-label">Не указано / неверно</div>
              <div class="ms-val" style="color:var(--warn)">${k.formatErrorCount}</div>
            </div>
          </div>
        </div>
      </div>

      <div class="card">
        <div class="card-header">
          <div>
            <h3 class="card-title">Журнал выявленных проблем и конфликтов (${esc(getPeriodLabel())})</h3>
            <div class="card-subtitle">Автоматическая сверка прокторов (2+ ауд.), самопрокторинга, пересечений аудиторий и заполненности полей</div>
          </div>
          <button type="button" class="btn btn-warn btn-sm" id="btnOverviewExportErrors">📋 Скачать отчет (.xlsx)</button>
        </div>

        <div class="issue-tabs">
          ${issueTabDefs.map((t) => `
            <button type="button" class="issue-tab-btn ${state.overviewIssueTab === t.id ? "active" : ""}" data-issue-tab="${t.id}" data-tooltip="${esc(t.tooltip)}" aria-label="${esc(t.label)}: ${esc(t.tooltip)}">
              <span>${esc(t.label)}</span>
              <span class="pill ${t.count === 0 ? "pill-ok" : t.sev === "critical" ? "pill-critical" : t.sev === "warning" ? "pill-warning" : "pill-error"}">${t.count}</span>
            </button>
          `).join("")}
        </div>

        <div id="issueCenterBody">${renderIssueCenterContent(state.overviewIssueTab)}</div>
      </div>
    `;

    // Bind events inside overview
    panel.querySelectorAll("[data-kpi-status]").forEach((el) => {
      el.addEventListener("click", () => {
        const st = el.dataset.kpiStatus;
        setFilter("status", st, { autoAdjustCalendar: false });
        if (st) switchTab("registry");
      });
    });

    panel.querySelectorAll("[data-filter-dept]").forEach((el) => {
      el.addEventListener("click", () => setFilter("department", el.dataset.filterDept, { autoAdjustCalendar: true }));
    });

    panel.querySelectorAll("[data-filter-lang]").forEach((el) => {
      el.addEventListener("click", () => setFilter("language", el.dataset.filterLang, { autoAdjustCalendar: true }));
    });

    panel.querySelectorAll("[data-jump-date]").forEach((el) => {
      el.addEventListener("click", () => jumpToCalendarDate(el.dataset.jumpDate));
    });

    panel.querySelectorAll("[data-issue-tab]").forEach((el) => {
      el.addEventListener("click", () => {
        state.overviewIssueTab = el.dataset.issueTab;
        renderOverviewTab();
      });
    });

    const expBtn = document.getElementById("btnOverviewExportErrors");
    if (expBtn) expBtn.addEventListener("click", exportErrorReport);

    bindIssueActionButtons(panel);
  }

  function renderIssueCenterContent(tabId) {
    const g = state.analysis.issueGroups;

    if (tabId === "proctorConflicts") {
      if (!g.proctorConflicts.length) return `<div class="empty-state"><div class="empty-state-ico">✅</div>Конфликтов прокторов (2+ аудитории в один слот) не обнаружено.</div>`;
      return `<div class="issue-list">${g.proctorConflicts.map((c) => `
        <div class="issue-card">
          <div class="issue-card-top">
            <div class="issue-card-title">
              <span class="pill pill-critical">${esc(c.id)}</span>
              <span>${esc(c.person)}</span>
              <span class="pill pill-muted">${esc(c.dateDisplay)} • ${esc(c.time)}</span>
              <span class="pill pill-critical">${c.rooms.length} разные аудитории</span>
            </div>
            <div class="issue-card-actions">
              <button type="button" class="btn btn-secondary btn-sm" data-cal-person-proctor="${esc(c.person)}" data-cal-date="${esc(c.dateIso)}">📅 В календаре</button>
            </div>
          </div>
          <div class="issue-events-grid">
            ${c.events.map((ev) => `
              <div class="issue-ev-mini">
                <strong>🏛 ${esc(ev.room)}</strong>
                <div>${esc(ev.discipline)} (${esc(ev.stream)})</div>
                <div class="issue-ev-meta"><span>Экзам.: ${esc(ev.examiner)}</span><span>Студ.: ${ev.students}</span></div>
              </div>
            `).join("")}
          </div>
        </div>
      `).join("")}</div>`;
    }

    if (tabId === "selfProctoring") {
      if (!g.selfProctoring.length) return `<div class="empty-state"><div class="empty-state-ico">✅</div>Случаев самопрокторинга (преподаватель назначен проктором на свой же экзамен) не обнаружено.</div>`;
      return `<div class="issue-list">${g.selfProctoring.map((c) => {
        const ev = c.event;
        return `
        <div class="issue-card">
          <div class="issue-card-top">
            <div class="issue-card-title">
              <span class="pill pill-critical">${esc(c.id)}</span>
              <span>${esc(c.person)}</span>
              <span class="pill pill-muted">${esc(c.dateDisplay)} • ${esc(c.time)}</span>
              <span class="pill pill-critical">Прокторинг собственного экзамена</span>
            </div>
            <div class="issue-card-actions">
              <button type="button" class="btn btn-secondary btn-sm" data-open-date="${esc(c.dateIso)}">📅 Открыть день</button>
            </div>
          </div>
          <div class="issue-events-grid">
            <div class="issue-ev-mini">
              <strong>🏛 ${esc(ev.room || "—")}</strong>
              <div>${esc(ev.discipline)} (${esc(ev.stream)})</div>
              <div class="issue-ev-meta"><span>Экзаменатор и Проктор: ${esc(c.person)}</span><span>Студ.: ${ev.students}</span></div>
            </div>
          </div>
        </div>`;
      }).join("")}</div>`;
    }

    if (tabId === "roomConflicts") {
      const isErr = state.checkRoomDisciplineConflict;
      const statusStrip = `
        <div style="margin-bottom:12px;padding:10px 12px;border-radius:8px;border:1px solid ${isErr ? "var(--danger-border)" : "var(--info-border)"};background:${isErr ? "var(--danger-bg)" : "var(--info-bg)"};display:flex;align-items:center;justify-content:space-between;gap:10px;flex-wrap:wrap">
          <div style="font-size:12.5px;color:${isErr ? "var(--danger-text)" : "var(--info-text)"}">
            <strong>${isErr ? "Активная проверка (считается критическим конфликтом)" : "Режим статистики (не считается ошибкой)"}</strong> — разные дисциплины допустимы в больших аудиториях при малых потоках.
          </div>
          <label class="online-toggle" style="background:var(--bg-elevated)">
            <input type="checkbox" id="inlineToggleRoomConflict" ${isErr ? "checked" : ""} />
            <span>Считать критической ошибкой</span>
          </label>
        </div>
      `;
      if (!g.roomConflicts.length) {
        return `${statusStrip}<div class="empty-state"><div class="empty-state-ico">✅</div>Случаев проведения разных дисциплин в одной аудитории в один слот не обнаружено.</div>`;
      }
      return `${statusStrip}<div class="issue-list">${g.roomConflicts.map((c) => `
        <div class="issue-card ${isErr ? "" : "sev-warning"}">
          <div class="issue-card-top">
            <div class="issue-card-title">
              <span class="pill ${isErr ? "pill-critical" : "pill-warning"}">${esc(c.id)}</span>
              <span>🏛 ${esc(c.room)}</span>
              <span class="pill pill-muted">${esc(c.dateDisplay)} • ${esc(c.time)}</span>
              <span class="pill ${isErr ? "pill-critical" : "pill-warning"}">${c.disciplines.length} разные дисциплины • всего ${c.totalStudents} студ.</span>
            </div>
            <div class="issue-card-actions">
              <button type="button" class="btn btn-secondary btn-sm" data-open-rooms="${esc(c.dateIso)}">🏛 В шахматке</button>
              <button type="button" class="btn btn-secondary btn-sm" data-open-date="${esc(c.dateIso)}">📅 В календаре</button>
            </div>
          </div>
          <div class="issue-events-grid">
            ${c.events.map((ev) => `
              <div class="issue-ev-mini">
                <strong>${esc(ev.discipline)}</strong>
                <div>${esc(ev.stream)} • ${esc(ev.language)} • <strong>${ev.students} студ.</strong></div>
                <div class="issue-ev-meta"><span>Экзам.: ${esc(ev.examiner)}</span><span>Проктор: ${esc(ev.proctorRaw || "Не назначен")}</span></div>
              </div>
            `).join("")}
          </div>
        </div>
      `).join("")}</div>`;
    }

    if (tabId === "roomProctorMismatches") {
      if (!g.roomProctorMismatches.length) return `<div class="empty-state"><div class="empty-state-ico">✅</div>Несогласованных совмещений потоков не обнаружено.</div>`;
      return `<div class="issue-list">${g.roomProctorMismatches.map((c) => `
        <div class="issue-card sev-warning">
          <div class="issue-card-top">
            <div class="issue-card-title">
              <span class="pill pill-warning">${esc(c.id)}</span>
              <span>🏛 ${esc(c.room)} — ${esc(c.discipline)}</span>
              <span class="pill pill-muted">${esc(c.dateDisplay)} • ${esc(c.time)} • всего ${c.totalStudents} ст.</span>
            </div>
            <div class="issue-card-actions">
              <button type="button" class="btn btn-secondary btn-sm" data-open-rooms="${esc(c.dateIso)}">🏛 В шахматке</button>
            </div>
          </div>
          <div class="issue-events-grid">
            ${c.events.map((ev) => `
              <div class="issue-ev-mini">
                <strong>${esc(ev.stream)} (${ev.students} студ.)</strong>
                <div>Проктор: ${ev.proctorRaw ? `<strong>${esc(ev.proctorRaw)}</strong>` : `<span class="pill pill-error">Не назначен</span>`}</div>
                <div class="issue-ev-meta"><span>${esc(ev.language)}</span><span>Экзам.: ${esc(ev.examiner)}</span></div>
              </div>
            `).join("")}
          </div>
        </div>
      `).join("")}</div>`;
    }

    if (tabId === "missingProctor") {
      if (!g.missingProctor.length) return `<div class="empty-state"><div class="empty-state-ico">✅</div>Для всех контролируемых событий назначены прокторы.</div>`;
      const preview = g.missingProctor.slice(0, 25);
      return `
        <div style="margin-bottom:10px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px;">
          <span class="card-subtitle">Всего без проктора: <strong>${g.missingProctor.length}</strong> событий${!state.includeOnlineProctor && g.onlineNoProctor.length ? ` (еще ${g.onlineNoProctor.length} «Онлайн» исключены переключателем в шапке)` : ""}.</span>
          <button type="button" class="btn btn-secondary btn-sm" data-goto-status="missing_proctor">Открыть все в реестре →</button>
        </div>
        <div class="data-table-wrap">
          <table class="data-table compact">
            <thead><tr><th>Дата и время</th><th>Аудитория</th><th>Поток</th><th>Дисциплина</th><th>Экзаменатор</th><th>Студ.</th></tr></thead>
            <tbody>
              ${preview.map((ev) => `
                <tr class="row-clickable" data-event-id="${esc(ev.id)}">
                  <td><strong>${esc(ev.dateDisplay)}</strong> ${esc(ev.time)}</td>
                  <td>${esc(ev.roomShort)} <span style="color:var(--text-muted)">(${esc(ev.building)})</span></td>
                  <td>${esc(ev.stream)}</td>
                  <td>${esc(ev.discipline)}</td>
                  <td>${esc(ev.examiner)}</td>
                  <td><strong>${ev.students}</strong>${ev.roomSlotStreamCount > 1 ? ` <span style="color:var(--text-muted)">(ауд: ${ev.roomSlotTotalStudents})</span>` : ""}</td>
                </tr>
              `).join("")}
            </tbody>
          </table>
        </div>
      `;
    }

    if (tabId === "formatErrors") {
      if (!g.formatErrors.length) return `<div class="empty-state"><div class="empty-state-ico">✅</div>У всех событий корректно указана форма проведения («Письменный» или «Тестирование»).</div>`;
      // Group by department for actionable summary
      const byDept = new Map();
      g.formatErrors.forEach((ev) => {
        if (!byDept.has(ev.department)) byDept.set(ev.department, { dept: ev.department, empty: 0, invalid: 0, total: 0 });
        const d = byDept.get(ev.department);
        d.total++;
        if (ev.formatStatus === "empty") d.empty++;
        else d.invalid++;
      });
      const rows = Array.from(byDept.values()).sort((a, b) => b.total - a.total);
      return `
        <div style="margin-bottom:10px;display:flex;justify-content:space-between;align-items:center;flex-wrap:wrap;gap:8px;">
          <span class="card-subtitle">Не заполнена форма: <strong>${state.analysis.kpis.formatEmptyCount}</strong> • Нестандартное значение: <strong>${state.analysis.kpis.formatInvalidCount}</strong> (допускаются только «Письменный» и «Тестирование»).</span>
          <button type="button" class="btn btn-secondary btn-sm" data-goto-status="format_error">Открыть все в реестре →</button>
        </div>
        <div class="data-table-wrap">
          <table class="data-table compact">
            <thead><tr><th>Факультет / отдел</th><th>Не заполнено</th><th>Нестандартная форма</th><th>Всего с ошибкой</th><th></th></tr></thead>
            <tbody>
              ${rows.map((r) => `
                <tr>
                  <td><strong>${esc(r.dept)}</strong></td>
                  <td>${r.empty}</td>
                  <td>${r.invalid}</td>
                  <td><span class="pill pill-error">${r.total}</span></td>
                  <td style="text-align:right"><button type="button" class="btn btn-ghost btn-sm" data-filter-dept-fmt="${esc(r.dept)}">Показать в реестре</button></td>
                </tr>
              `).join("")}
            </tbody>
          </table>
        </div>
      `;
    }
    return "";
  }

  function bindIssueActionButtons(root) {
    root.querySelectorAll("[data-open-date]").forEach((b) => {
      b.addEventListener("click", () => jumpToCalendarDate(b.dataset.openDate));
    });
    root.querySelectorAll("[data-open-rooms]").forEach((b) => {
      b.addEventListener("click", () => jumpToRoomsDate(b.dataset.openRooms));
    });
    root.querySelectorAll("[data-cal-person-proctor]").forEach((b) => {
      b.addEventListener("click", () => {
        Object.keys(state.filters).forEach((k) => (state.filters[k] = ""));
        state.filters.proctor = b.dataset.calPersonProctor;
        syncFilterControls();
        recomputeFiltered(false);
        jumpToCalendarDate(b.dataset.calDate);
        renderHeaderAndBadges();
      });
    });
    root.querySelectorAll("[data-goto-status]").forEach((b) => {
      b.addEventListener("click", () => {
        setFilter("status", b.dataset.gotoStatus, { autoAdjustCalendar: false });
        switchTab("registry");
      });
    });
    root.querySelectorAll("[data-filter-dept-fmt]").forEach((b) => {
      b.addEventListener("click", () => {
        Object.keys(state.filters).forEach((k) => (state.filters[k] = ""));
        state.filters.department = b.dataset.filterDeptFmt;
        state.filters.status = "format_error";
        syncFilterControls();
        recomputeFiltered(false);
        switchTab("registry");
        renderHeaderAndBadges();
      });
    });
    root.querySelectorAll("[data-event-id]").forEach((tr) => {
      tr.addEventListener("click", () => openEventModal(tr.dataset.eventId));
    });
    const inlineRoomToggle = root.querySelector("#inlineToggleRoomConflict");
    if (inlineRoomToggle) {
      inlineRoomToggle.addEventListener("change", (e) => {
        state.checkRoomDisciplineConflict = e.target.checked;
        runAnalysis();
        recomputeFiltered(false);
        renderAll();
      });
    }
  }

  // ---------- TAB 2: Exam Calendar with Filter Highlighting ----------
  function renderCalendarTab() {
    const panel = document.getElementById("panel-calendar");
    const filtering = hasActiveFilters();
    const allEvents = state.analysis.events;
    const filtEvents = state.filteredEvents;

    // Group events by dateIso (both all and filtered)
    const allByDate = new Map();
    allEvents.forEach((ev) => {
      if (!ev.dateIso) return;
      if (!allByDate.has(ev.dateIso)) allByDate.set(ev.dateIso, []);
      allByDate.get(ev.dateIso).push(ev);
    });

    const filtByDate = new Map();
    const filtByMonth = new Map();
    filtEvents.forEach((ev) => {
      if (!ev.dateIso) return;
      if (!filtByDate.has(ev.dateIso)) filtByDate.set(ev.dateIso, []);
      filtByDate.get(ev.dateIso).push(ev);
      if (ev.monthKey) filtByMonth.set(ev.monthKey, (filtByMonth.get(ev.monthKey) || 0) + 1);
    });

    // Determine max daily count for heat scaling
    let maxDaily = 1;
    (filtering ? filtByDate : allByDate).forEach((arr) => {
      if (arr.length > maxDaily) maxDaily = arr.length;
    });

    const year = state.calYear;
    const month = state.calMonth; // 1..12
    const curMonthKey = `${year}-${String(month).padStart(2, "0")}`;

    // Build calendar cells (Mon..Sun grid)
    const firstDay = new Date(year, month - 1, 1);
    const daysInMonth = new Date(year, month, 0).getDate();
    const startWeekday = (firstDay.getDay() + 6) % 7; // 0 = Mon .. 6 = Sun
    const totalCells = Math.ceil((startWeekday + daysInMonth) / 7) * 7;

    let cellsHtml = "";
    for (let i = 0; i < totalCells; i++) {
      const dayNum = i - startWeekday + 1;
      const cellDate = new Date(year, month - 1, dayNum);
      const isOutside = dayNum < 1 || dayNum > daysInMonth;
      const cY = cellDate.getFullYear();
      const cM = cellDate.getMonth() + 1;
      const cD = cellDate.getDate();
      const iso = `${cY}-${String(cM).padStart(2, "0")}-${String(cD).padStart(2, "0")}`;
      const wd = i % 7;
      const isWeekend = wd === 5 || wd === 6;

      if (isOutside) {
        cellsHtml += `<div class="cal-cell outside"><div class="cal-cell-top"><span class="cal-day-num">${cD}</span></div></div>`;
        continue;
      }

      const dayAll = allByDate.get(iso) || [];
      const dayFilt = filtByDate.get(iso) || [];
      const activeList = filtering ? dayFilt : dayAll;

      const hasCrit = activeList.some((e) => e.hasCritical);
      const hasErr = activeList.some((e) => e.hasMissingProctor || e.hasFormatError);
      const hasWarn = activeList.some((e) => e.hasWarning);
      const totalStud = activeList.reduce((s, e) => s + e.students, 0);
      const slots = Array.from(new Set(activeList.map((e) => e.time).filter((t) => t && t !== "—"))).sort();

      let cls = "cal-cell";
      if (state.calSelectedDate === iso) cls += " selected";

      if (state.calHighlightMode === "status") {
        if (activeList.length > 0) {
          if (hasCrit) cls += " status-critical";
          else if (hasErr) cls += " status-error";
          else if (hasWarn) cls += " status-warning";
          else cls += " status-ok";
        } else if (filtering && dayAll.length > 0) {
          cls += " dimmed";
        }
      } else {
        // "filters" / load heat mode
        if (activeList.length > 0) {
          const ratio = activeList.length / maxDaily;
          const tier = ratio >= 0.75 ? 4 : ratio >= 0.45 ? 3 : ratio >= 0.2 ? 2 : 1;
          cls += ` heat-${tier}`;
          if (filtering) cls += " filter-glow";
        } else if (filtering && dayAll.length > 0) {
          cls += " dimmed";
        }
      }

      const dotsHtml = activeList.length
        ? `<div class="cal-dots">
            ${hasCrit ? `<span class="cal-dot dot-crit" title="Есть критический конфликт"></span>` : ""}
            ${hasErr ? `<span class="cal-dot dot-err" title="Есть пропуск проктора или формы"></span>` : ""}
            ${!hasCrit && !hasErr && hasWarn ? `<span class="cal-dot dot-warn" title="Есть предупреждение"></span>` : ""}
            ${!hasCrit && !hasErr && !hasWarn ? `<span class="cal-dot dot-ok" title="Без замечаний"></span>` : ""}
          </div>`
        : "";

      let bodyHtml = "";
      if (activeList.length > 0) {
        bodyHtml = `
          <div class="cal-cell-stats">
            <div class="cal-match-badge">
              <span>${activeList.length} экз.</span>
              <span class="cal-students-sub">${totalStud} ст.</span>
            </div>
            ${filtering && dayAll.length > activeList.length ? `<div class="cal-students-sub">из ${dayAll.length} за день</div>` : ""}
          </div>
          <div class="cal-slots-strip">
            ${slots.map((sl) => `<span class="cal-slot-chip">${esc(sl)}</span>`).join("")}
          </div>
        `;
      } else if (filtering && dayAll.length > 0) {
        bodyHtml = `<div class="cal-students-sub" style="margin-top:auto">всего ${dayAll.length} экз.</div>`;
      }

      cellsHtml += `
        <button type="button" class="${cls}" data-cal-day="${esc(iso)}">
          <div class="cal-cell-top">
            <span class="cal-day-num ${isWeekend ? "is-weekend" : ""}">${cD}</span>
            ${dotsHtml}
          </div>
          ${bodyHtml}
        </button>
      `;
    }

    // Active months pills
    const monthPillsHtml = state.analysis.facets.months
      .map((m) => {
        const isAct = m.key === curMonthKey;
        const fCnt = filtByMonth.get(m.key) || 0;
        const cntLabel = filtering ? `${fCnt} / ${m.count}` : `${m.count}`;
        return `
          <button type="button" class="month-pill ${isAct ? "active" : ""}" data-jump-month="${m.year}-${m.month}">
            <span>${esc(m.label)}</span>
            <span class="tab-badge ${isAct ? "badge-neutral" : fCnt > 0 && filtering ? "badge-primary" : "badge-neutral"}">${cntLabel}</span>
          </button>
        `;
      })
      .join("");

    // Inspector panel content
    const selIso = state.calSelectedDate;
    const selDayAll = selIso ? allByDate.get(selIso) || [] : [];
    const selDayFilt = selIso ? filtByDate.get(selIso) || [] : [];
    const showList = filtering && state.calInspectorScope === "filtered" ? selDayFilt : selDayAll;

    const slotsGrouped = new Map();
    showList.forEach((ev) => {
      const t = ev.time || "—";
      if (!slotsGrouped.has(t)) slotsGrouped.set(t, []);
      slotsGrouped.get(t).push(ev);
    });
    const sortedSlots = Array.from(slotsGrouped.keys()).sort();

    let inspectorBodyHtml = "";
    if (!selIso) {
      inspectorBodyHtml = `<div class="empty-state"><div class="empty-state-ico">📅</div>Выберите любой день в календаре, чтобы увидеть расписание экзаменов по слотам.</div>`;
    } else if (!showList.length) {
      inspectorBodyHtml = `<div class="empty-state"><div class="empty-state-ico">🔍</div>На ${esc(E.formatDateHuman(selIso))} нет событий${filtering && state.calInspectorScope === "filtered" && selDayAll.length ? ` по активным фильтрам (всего в этот день: ${selDayAll.length})` : ""}.</div>`;
    } else {
      inspectorBodyHtml = sortedSlots
        .map((t) => {
          const list = slotsGrouped.get(t);
          const slotStud = list.reduce((s, e) => s + e.students, 0);
          return `
            <div>
              <div class="slot-group-header">
                <span>🕒 Слот ${esc(t)}</span>
                <span style="color:var(--text-muted);font-weight:600">${list.length} пот. • ${slotStud} студ.</span>
              </div>
              ${list.map((ev) => renderEventCard(ev)).join("")}
            </div>
          `;
        })
        .join("");
    }

    const legendHtml =
      state.calHighlightMode === "status"
        ? `
          <span class="legend-item"><span class="legend-swatch" style="background:var(--danger-bg);border-color:var(--danger-border)"></span>Критический конфликт</span>
          <span class="legend-item"><span class="legend-swatch" style="background:var(--warn-bg);border-color:var(--warn-border)"></span>Пропуск проктора / формы</span>
          <span class="legend-item"><span class="legend-swatch" style="background:var(--info-bg);border-color:var(--info-border)"></span>Предупреждение</span>
          <span class="legend-item"><span class="legend-swatch" style="background:var(--ok-bg);border-color:var(--ok-border)"></span>Без замечаний</span>
        `
        : `
          <span class="legend-item"><span class="legend-swatch" style="background:var(--cal-h1)"></span>Малая нагрузка</span>
          <span class="legend-item"><span class="legend-swatch" style="background:var(--cal-h2)"></span>Средняя</span>
          <span class="legend-item"><span class="legend-swatch" style="background:var(--cal-h3)"></span>Высокая</span>
          <span class="legend-item"><span class="legend-swatch" style="background:var(--cal-h4);border-color:var(--primary)"></span>Пик / максимум</span>
          <span class="legend-item"><span class="cal-dot dot-crit"></span>Конфликт</span>
          <span class="legend-item"><span class="cal-dot dot-err"></span>Пропуск</span>
        `;

    panel.innerHTML = `
      <div class="calendar-toolbar">
        <div class="cal-month-pills">${monthPillsHtml}</div>

        <div class="cal-nav-group">
          <button type="button" class="btn btn-secondary btn-sm" id="calPrevMonth" aria-label="Предыдущий месяц">◀</button>
          <div class="cal-current-title">${esc(E.MONTH_NAMES_RU[month - 1])} ${year}</div>
          <button type="button" class="btn btn-secondary btn-sm" id="calNextMonth" aria-label="Следующий месяц">▶</button>
        </div>

        <div class="segmented" role="group" aria-label="Режим подсветки календаря">
          <button type="button" class="${state.calHighlightMode === "filters" ? "active" : ""}" data-cal-mode="filters">Подсветка фильтров и нагрузки</button>
          <button type="button" class="${state.calHighlightMode === "status" ? "active" : ""}" data-cal-mode="status">Статус контроля (ошибки)</button>
        </div>
      </div>

      <div class="calendar-layout">
        <div class="card cal-grid-card">
          <div class="cal-weekdays">
            <div class="cal-wd">Пн</div>
            <div class="cal-wd">Вт</div>
            <div class="cal-wd">Ср</div>
            <div class="cal-wd">Чт</div>
            <div class="cal-wd">Пт</div>
            <div class="cal-wd weekend">Сб</div>
            <div class="cal-wd weekend">Вс</div>
          </div>
          <div class="cal-days">${cellsHtml}</div>
          <div class="cal-legend">${legendHtml}</div>
        </div>

        <aside class="card day-inspector" aria-label="Детализация выбранного дня">
          <div class="day-inspector-head">
            <h3 class="day-inspector-title">${selIso ? esc(E.formatDateHuman(selIso)) : "День не выбран"}</h3>
            <div class="day-inspector-meta">
              <div class="day-inspector-pills">
                <span class="pill pill-muted">${showList.length} событий</span>
                <span class="pill pill-muted">${showList.reduce((s, e) => s + e.students, 0)} студ.</span>
                ${showList.some((e) => e.hasCritical) ? `<span class="pill pill-critical">${showList.filter((e) => e.hasCritical).length} с конфл.</span>` : ""}
              </div>
              ${filtering && selIso ? `
                <div class="segmented">
                  <button type="button" class="${state.calInspectorScope === "filtered" ? "active" : ""}" data-cal-scope="filtered">По фильтру (${selDayFilt.length})</button>
                  <button type="button" class="${state.calInspectorScope === "all" ? "active" : ""}" data-cal-scope="all">Весь день (${selDayAll.length})</button>
                </div>
              ` : ""}
            </div>
          </div>
          <div class="day-inspector-body">${inspectorBodyHtml}</div>
        </aside>
      </div>
    `;

    // Bind calendar listeners
    panel.querySelectorAll("[data-jump-month]").forEach((b) => {
      b.addEventListener("click", () => {
        const [y, m] = b.dataset.jumpMonth.split("-").map(Number);
        state.calYear = y;
        state.calMonth = m;
        const mKey = `${y}-${String(m).padStart(2, "0")}`;
        const firstEv = (filtering ? filtEvents : allEvents).find((e) => e.monthKey === mKey) || allEvents.find((e) => e.monthKey === mKey);
        if (firstEv) state.calSelectedDate = firstEv.dateIso;
        renderCalendarTab();
      });
    });

    document.getElementById("calPrevMonth").addEventListener("click", () => {
      if (state.calMonth === 1) { state.calMonth = 12; state.calYear--; }
      else state.calMonth--;
      renderCalendarTab();
    });

    document.getElementById("calNextMonth").addEventListener("click", () => {
      if (state.calMonth === 12) { state.calMonth = 1; state.calYear++; }
      else state.calMonth++;
      renderCalendarTab();
    });

    panel.querySelectorAll("[data-cal-mode]").forEach((b) => {
      b.addEventListener("click", () => {
        state.calHighlightMode = b.dataset.calMode;
        renderCalendarTab();
      });
    });

    panel.querySelectorAll("[data-cal-scope]").forEach((b) => {
      b.addEventListener("click", () => {
        state.calInspectorScope = b.dataset.calScope;
        renderCalendarTab();
      });
    });

    panel.querySelectorAll("[data-cal-day]").forEach((cell) => {
      cell.addEventListener("click", () => {
        state.calSelectedDate = cell.dataset.calDay;
        renderCalendarTab();
      });
    });

    panel.querySelectorAll("[data-event-id]").forEach((card) => {
      card.addEventListener("click", () => openEventModal(card.dataset.eventId));
    });
  }

  function renderEventCard(ev) {
    const mergedTag =
      !ev.isOnline && ev.roomSlotStreamCount > 1
        ? `<span class="pill pill-muted" title="В этой аудитории совмещено ${ev.roomSlotStreamCount} потоков">в ауд.: ${ev.roomSlotTotalStudents} ст. (${ev.roomSlotStreamCount} пот.)</span>`
        : "";
    const proctorHtml = ev.proctorRaw
      ? `<span>🛡 <strong>${esc(ev.proctorRaw)}</strong></span>`
      : ev.hasOnlineNoProctor
        ? `<span class="pill pill-warning">Онлайн (без проктора)</span>`
        : `<span class="pill pill-error">Проктор не назначен</span>`;

    const fmtBadge =
      ev.formatStatus === "valid"
        ? `<span class="pill pill-ok">${esc(ev.formatCanonical)}</span>`
        : `<span class="pill pill-error">${ev.formatStatus === "empty" ? "Форма не указана" : `Форма: ${esc(ev.formatRaw)}`}</span>`;

    const issuesHtml = ev.issues
      .filter((i) => i.code !== "INVALID_FORMAT") // format already shown cleanly above, keep structural alerts prominent
      .map((i) => `<span class="pill pill-${i.severity}">${esc(i.label)}</span>`)
      .join("");

    return `
      <div class="event-card sev-${ev.severity}" data-event-id="${esc(ev.id)}">
        <div class="event-card-head">
          <div class="event-card-disc">${esc(ev.discipline)}</div>
          <span class="pill pill-muted">${ev.students} ст.</span>
        </div>
        <div class="event-card-row">
          <span>🏛 <strong>${esc(ev.roomShort)}</strong> (${esc(ev.building)})</span>
          ${mergedTag}
        </div>
        <div class="event-card-row">
          <span>🎓 ${esc(ev.examiner || "—")}</span>
          ${proctorHtml}
        </div>
        <div class="event-card-row">
          <span>${esc(ev.stream)} • ${esc(ev.language)} • Курс: ${esc(ev.courseRaw || "—")}</span>
          ${fmtBadge}
        </div>
        ${ev.programs.length ? `<div class="event-card-row" style="font-size:11.5px;color:var(--text-muted)">ОП: ${esc(ev.programs.slice(0, 3).join("; "))}${ev.programs.length > 3 ? ` + еще ${ev.programs.length - 3}` : ""}</div>` : ""}
        ${issuesHtml ? `<div class="event-card-issues">${issuesHtml}</div>` : ""}
      </div>
    `;
  }

  // ---------- TAB 3: Auditorium Load Matrix ----------
  function renderRoomsTab() {
    const panel = document.getElementById("panel-rooms");
    const fe = state.filteredEvents;
    const availDates = Array.from(new Set(fe.map((e) => e.dateIso).filter(Boolean))).sort();
    const availBuildings = Array.from(new Set(fe.map((e) => e.building).filter(Boolean))).sort((a, b) => a.localeCompare(b, "ru"));
    const times = state.analysis.facets.times.length ? state.analysis.facets.times : ["09:00", "11:20", "13:40", "16:00"];

    if (availDates.length && !availDates.includes(state.roomsSelectedDate)) {
      state.roomsSelectedDate = availDates[0];
    }

    // Check which dates have room conflicts
    const dateConflictSet = new Set(fe.filter((e) => e.hasRoomConflict).map((e) => e.dateIso));

    const scopedEvents = fe.filter((ev) => !state.roomsBuildingFilter || ev.building === state.roomsBuildingFilter);

    // Group unique rooms by building
    const roomsByBuilding = new Map();
    scopedEvents.forEach((ev) => {
      if (!roomsByBuilding.has(ev.building)) roomsByBuilding.set(ev.building, new Map());
      const bm = roomsByBuilding.get(ev.building);
      if (!bm.has(ev.room)) {
        bm.set(ev.room, {
          room: ev.room,
          roomShort: ev.roomShort,
          building: ev.building,
          isOnline: ev.isOnline,
          events: []
        });
      }
      bm.get(ev.room).events.push(ev);
    });

    const buildingsSorted = Array.from(roomsByBuilding.keys()).sort((a, b) => {
      if (a === "Онлайн") return 1;
      if (b === "Онлайн") return -1;
      return a.localeCompare(b, "ru");
    });

    let matrixHtml = "";
    if (!scopedEvents.length) {
      matrixHtml = `<div class="card"><div class="empty-state"><div class="empty-state-ico">🏛</div>Нет событий по выбранным фильтрам.</div></div>`;
    } else if (state.roomsMode === "day") {
      const selDate = state.roomsSelectedDate;
      let tbodyHtml = "";

      buildingsSorted.forEach((bldg) => {
        const roomsMap = roomsByBuilding.get(bldg);
        const roomsList = Array.from(roomsMap.values())
          .filter((r) => r.events.some((e) => e.dateIso === selDate))
          .sort((a, b) => a.roomShort.localeCompare(b.roomShort, "ru", { numeric: true }));

        if (!roomsList.length) return;

        tbodyHtml += `<tr class="matrix-building-row"><td colspan="${times.length + 1}">🏢 ${esc(bldg)} (${roomsList.length} ауд.)</td></tr>`;

        roomsList.forEach((rObj) => {
          const dayEvs = rObj.events.filter((e) => e.dateIso === selDate);
          const dayStud = dayEvs.reduce((s, e) => s + e.students, 0);

          let rowCells = `<td><strong>${esc(rObj.roomShort)}</strong><div style="font-size:11px;color:var(--text-muted)">${dayEvs.length} пот. • ${dayStud} ст. за день</div></td>`;

          times.forEach((t) => {
            const slotEvs = dayEvs.filter((e) => e.time === t);
            if (!slotEvs.length) {
              rowCells += `<td class="matrix-cell matrix-cell-empty">—</td>`;
              return;
            }
            const totStud = slotEvs.reduce((s, e) => s + e.students, 0);
            const discs = Array.from(new Set(slotEvs.map((e) => e.discipline)));
            const proctors = Array.from(new Set(slotEvs.map((e) => e.proctorRaw).filter(Boolean)));
            const hasNoProc = slotEvs.some((e) => e.hasMissingProctor);
            const hasMultiDisc = !rObj.isOnline && discs.length >= 2;
            const isRoomConf = hasMultiDisc && state.checkRoomDisciplineConflict;

            let boxCls = "room-slot-box";
            if (isRoomConf) boxCls += " room-conflict";
            else if (totStud >= 50) boxCls += " load-high";
            else if (totStud >= 30) boxCls += " load-med";

            const slotKeyAttr = `${selDate}|${t}|${rObj.room}`;
            rowCells += `
              <td class="matrix-cell">
                <div class="${boxCls}" data-room-slot="${esc(slotKeyAttr)}">
                  <div class="rs-top">
                    <span class="pill ${isRoomConf ? "pill-critical" : totStud >= 50 ? "pill-error" : "pill-muted"}">${totStud} ст.</span>
                    ${slotEvs.length > 1 ? `<span class="pill pill-muted">${slotEvs.length} пот.</span>` : ""}
                  </div>
                  ${isRoomConf ? `<div style="margin-bottom:4px"><span class="pill pill-critical">КОНФЛИКТ: ${discs.length} дисц.</span></div>` : hasMultiDisc ? `<div style="margin-bottom:4px"><span class="pill pill-warning">${discs.length} дисц. (совм.)</span></div>` : ""}
                  <div class="rs-disc">${esc(discs.join(" / "))}</div>
                  <div class="rs-meta">
                    ${proctors.length ? `🛡 ${esc(proctors.join(", "))}` : ""}
                    ${hasNoProc ? `<span class="pill pill-error" style="margin-top:3px">Без проктора</span>` : ""}
                  </div>
                </div>
              </td>
            `;
          });

          tbodyHtml += `<tr>${rowCells}</tr>`;
        });
      });

      if (!tbodyHtml) {
        tbodyHtml = `<tr><td colspan="${times.length + 1}"><div class="empty-state">На ${esc(E.formatDateHuman(selDate))} нет занятых аудиторий в выбранном корпусе.</div></td></tr>`;
      }

      matrixHtml = `
        <div class="matrix-wrap">
          <table class="matrix-table">
            <thead>
              <tr>
                <th>Аудитория (${esc(E.formatDateHuman(selDate))})</th>
                ${times.map((t) => `<th>🕒 ${esc(t)}</th>`).join("")}
              </tr>
            </thead>
            <tbody>${tbodyHtml}</tbody>
          </table>
        </div>
      `;
    } else {
      // Period overview matrix: Room x Dates
      let tbodyHtml = "";
      buildingsSorted.forEach((bldg) => {
        const roomsList = Array.from(roomsByBuilding.get(bldg).values()).sort((a, b) =>
          a.roomShort.localeCompare(b.roomShort, "ru", { numeric: true })
        );
        tbodyHtml += `<tr class="matrix-building-row"><td colspan="${availDates.length + 1}">🏢 ${esc(bldg)} (${roomsList.length} ауд.)</td></tr>`;
        roomsList.forEach((rObj) => {
          let rowCells = `<td><strong>${esc(rObj.roomShort)}</strong><div style="font-size:11px;color:var(--text-muted)">${rObj.events.length} пот. • ${rObj.events.reduce((s, e) => s + e.students, 0)} ст.</div></td>`;
          availDates.forEach((dIso) => {
            const dEvs = rObj.events.filter((e) => e.dateIso === dIso);
            if (!dEvs.length) {
              rowCells += `<td class="matrix-cell-empty">—</td>`;
              return;
            }
            const slotsCnt = new Set(dEvs.map((e) => e.time)).size;
            const dStud = dEvs.reduce((s, e) => s + e.students, 0);
            const hasConf = dEvs.some((e) => e.hasRoomConflict);
            rowCells += `
              <td style="min-width:96px;padding:5px">
                <button type="button" class="period-cell-btn ${hasConf ? "has-conflict" : ""}" data-open-room-day="${esc(dIso)}" data-open-room-bldg="${esc(bldg)}" title="Открыть шахматку за ${esc(E.formatDateHuman(dIso))}">
                  <div style="font-weight:800;font-size:12px">${slotsCnt} сл.</div>
                  <div style="font-size:11px;color:var(--text-secondary)">${dStud} ст.</div>
                  ${hasConf ? `<div style="font-size:10px;color:var(--danger);font-weight:700">конфл.</div>` : ""}
                </button>
              </td>
            `;
          });
          tbodyHtml += `<tr>${rowCells}</tr>`;
        });
      });

      matrixHtml = `
        <div class="matrix-wrap">
          <table class="matrix-table">
            <thead>
              <tr>
                <th>Аудитория / Дата</th>
                ${availDates.map((d) => `<th>${esc(d.slice(8, 10))}.${esc(d.slice(5, 7))}</th>`).join("")}
              </tr>
            </thead>
            <tbody>${tbodyHtml}</tbody>
          </table>
        </div>
      `;
    }

    // Top busiest physical rooms
    const topRooms = state.analysis.roomStats.filter((r) => !r.isOnline).slice(0, 6);

    panel.innerHTML = `
      <div class="rooms-toolbar">
        <div class="segmented">
          <button type="button" class="${state.roomsMode === "day" ? "active" : ""}" data-rooms-mode="day">По дате (слоты 09:00–16:00)</button>
          <button type="button" class="${state.roomsMode === "period" ? "active" : ""}" data-rooms-mode="period">Сводная за период (все даты)</button>
        </div>

        <div class="cal-month-pills">
          <button type="button" class="month-pill ${state.roomsBuildingFilter === "" ? "active" : ""}" data-room-bldg="">Все корпуса</button>
          ${availBuildings.map((b) => `
            <button type="button" class="month-pill ${state.roomsBuildingFilter === b ? "active" : ""}" data-room-bldg="${esc(b)}">${esc(b.length > 32 ? b.slice(0, 30) + "…" : b)}</button>
          `).join("")}
        </div>
      </div>

      ${state.roomsMode === "day" ? `
        <div class="date-pills-strip">
          ${availDates.map((d) => {
            const label = `${d.slice(8, 10)}.${d.slice(5, 7)}.${d.slice(0, 4)}`;
            const isConf = dateConflictSet.has(d);
            return `
              <button type="button" class="date-pill ${state.roomsSelectedDate === d ? "active" : ""}" data-rooms-date="${esc(d)}">
                <span>${esc(label)}</span>
                ${isConf ? `<span class="cal-dot dot-crit" title="В этот день есть конфликт аудитории"></span>` : ""}
              </button>
            `;
          }).join("")}
        </div>
      ` : ""}

      ${matrixHtml}

      <div class="card" style="margin-top:16px">
        <div class="card-header">
          <div>
            <h3 class="card-title">Топ самых загруженных аудиторий (${esc(getPeriodLabel())})</h3>
            <div class="card-subtitle">Максимальная разовая посадка и число занятых слотов</div>
          </div>
        </div>
        <div class="issue-events-grid">
          ${topRooms.map((r) => `
            <div class="issue-ev-mini" style="cursor:pointer" data-filter-room="${esc(r.room)}">
              <strong>🏛 ${esc(r.roomShort)} <span style="font-weight:500;color:var(--text-muted)">(${esc(r.building)})</span></strong>
              <div class="issue-ev-meta">
                <span>Слотов: <strong>${r.slotsCount}</strong></span>
                <span>Пик: <strong>${r.maxSlotStudents} ст.</strong></span>
                <span>Всего: <strong>${r.studentsTotal} ст.</strong></span>
                ${r.conflictSlotsCount ? `<span class="pill pill-critical">${r.conflictSlotsCount} конфл.</span>` : ""}
              </div>
            </div>
          `).join("")}
        </div>
      </div>
    `;

    // Bind events
    panel.querySelectorAll("[data-rooms-mode]").forEach((b) => {
      b.addEventListener("click", () => {
        state.roomsMode = b.dataset.roomsMode;
        renderRoomsTab();
      });
    });
    panel.querySelectorAll("[data-room-bldg]").forEach((b) => {
      b.addEventListener("click", () => {
        state.roomsBuildingFilter = b.dataset.roomBldg;
        renderRoomsTab();
      });
    });
    panel.querySelectorAll("[data-rooms-date]").forEach((b) => {
      b.addEventListener("click", () => {
        state.roomsSelectedDate = b.dataset.roomsDate;
        renderRoomsTab();
      });
    });
    panel.querySelectorAll("[data-open-room-day]").forEach((b) => {
      b.addEventListener("click", () => {
        state.roomsSelectedDate = b.dataset.openRoomDay;
        state.roomsMode = "day";
        renderRoomsTab();
      });
    });
    panel.querySelectorAll("[data-room-slot]").forEach((box) => {
      box.addEventListener("click", () => {
        const [dIso, t, roomName] = box.dataset.roomSlot.split("|");
        openRoomSlotModal(dIso, t, roomName);
      });
    });
    panel.querySelectorAll("[data-filter-room]").forEach((el) => {
      el.addEventListener("click", () => setFilter("rooms", [el.dataset.filterRoom], { autoAdjustCalendar: true }));
    });
  }

  // ---------- TAB 4: Proctors & Examiners Workload ----------
  function renderStaffTab() {
    const panel = document.getElementById("panel-staff");
    const q = state.staffSearch.trim().toLowerCase();

    const pList = state.analysis.proctorStats.filter((x) => !q || x.name.toLowerCase().includes(q));
    const eList = state.analysis.examinerStats.filter((x) => !q || x.name.toLowerCase().includes(q));
    const dList = state.analysis.dualRoleStats.filter((x) => !q || x.name.toLowerCase().includes(q));

    const sortFn = (a, b, mode) => {
      if (mode === "name") return a.name.localeCompare(b.name, "ru");
      if (mode === "slots") return (b.slotsCount || b.totalSlots) - (a.slotsCount || a.totalSlots);
      if (mode === "students") return (b.studentsTotal || 0) - (a.studentsTotal || 0);
    // conflicts
      const ca = a.totalConflicts !== undefined ? a.totalConflicts : a.selfProctoringCount || 0;
      const cb = b.totalConflicts !== undefined ? b.totalConflicts : b.selfProctoringCount || 0;
      return cb - ca || (b.slotsCount || b.totalSlots) - (a.slotsCount || a.totalSlots);
    };

    let tableHtml = "";
    if (state.staffSubTab === "proctors") {
      const sorted = [...pList].sort((a, b) => sortFn(a, b, state.staffSort));
      const maxSlots = sorted.length ? Math.max(...sorted.map((s) => s.slotsCount), 1) : 1;
      tableHtml = `
        <table class="data-table">
          <thead>
            <tr>
              <th>Проктор</th>
              <th>Слотов (нагрузка)</th>
              <th>Потоков</th>
              <th>Студентов</th>
              <th>Активных дней</th>
              <th>Конфликты</th>
              <th style="text-align:right">Действия</th>
            </tr>
          </thead>
          <tbody>
            ${sorted.length ? sorted.map((s) => `
              <tr class="${s.totalConflicts ? "row-critical" : ""}">
                <td><strong>${esc(s.name)}</strong><div style="font-size:11px;color:var(--text-muted)">Ауд.: ${esc(s.rooms.slice(0, 4).join(", "))}${s.rooms.length > 4 ? ` +${s.rooms.length - 4}` : ""}</div></td>
                <td>
                  <span class="workload-bar"><span style="width:${Math.round((s.slotsCount / maxSlots) * 100)}%"></span></span>
                  <strong>${s.slotsCount}</strong>
                </td>
                <td>${s.eventsCount}</td>
                <td>${s.studentsTotal.toLocaleString("ru-RU")}</td>
                <td>${s.daysCount} дн. <span style="font-size:11px;color:var(--text-muted)">(${s.days.map((d) => d.slice(8, 10) + "." + d.slice(5, 7)).join(", ")})</span></td>
                <td>
                  ${s.proctorConflicts ? `<span class="pill pill-critical">2+ ауд.: ${s.proctorConflicts}</span> ` : ""}
                  ${s.selfProctoringCount ? `<span class="pill pill-critical">Самопрокт.: ${s.selfProctoringCount}</span>` : ""}
                  ${!s.totalConflicts ? `<span class="pill pill-ok">Норма</span>` : ""}
                </td>
                <td style="text-align:right">
                  <button type="button" class="btn btn-secondary btn-sm" data-staff-cal="proctor" data-staff-name="${esc(s.name)}">📅 В календарь →</button>
                </td>
              </tr>
            `).join("") : `<tr><td colspan="7"><div class="empty-state">Прокторы не найдены</div></td></tr>`}
          </tbody>
        </table>
      `;
    } else if (state.staffSubTab === "examiners") {
      const sorted = [...eList].sort((a, b) => sortFn(a, b, state.staffSort));
      const maxSlots = sorted.length ? Math.max(...sorted.map((s) => s.slotsCount), 1) : 1;
      tableHtml = `
        <table class="data-table">
          <thead>
            <tr>
              <th>Экзаменатор</th>
              <th>Слотов</th>
              <th>Потоков</th>
              <th>Студентов</th>
              <th>Дней</th>
              <th>Контроль</th>
              <th style="text-align:right">Действия</th>
            </tr>
          </thead>
          <tbody>
            ${sorted.length ? sorted.map((s) => `
              <tr class="${s.selfProctoringCount ? "row-critical" : ""}">
                <td><strong>${esc(s.name)}</strong><div style="font-size:11px;color:var(--text-muted)">${esc(s.disciplines.join("; "))}</div></td>
                <td>
                  <span class="workload-bar"><span style="width:${Math.round((s.slotsCount / maxSlots) * 100)}%"></span></span>
                  <strong>${s.slotsCount}</strong>
                </td>
                <td>${s.eventsCount}</td>
                <td>${s.studentsTotal.toLocaleString("ru-RU")}</td>
                <td>${s.daysCount} дн.</td>
                <td>
                  ${s.selfProctoringCount ? `<span class="pill pill-critical">Самопрокт.: ${s.selfProctoringCount}</span> ` : ""}
                  ${s.missingProctorEvents ? `<span class="pill pill-error">Без проктора: ${s.missingProctorEvents}</span>` : ""}
                  ${!s.selfProctoringCount && !s.missingProctorEvents ? `<span class="pill pill-ok">Норма</span>` : ""}
                </td>
                <td style="text-align:right">
                  <button type="button" class="btn btn-secondary btn-sm" data-staff-cal="examiner" data-staff-name="${esc(s.name)}">📅 В календарь →</button>
                </td>
              </tr>
            `).join("") : `<tr><td colspan="7"><div class="empty-state">Экзаменаторы не найдены</div></td></tr>`}
          </tbody>
        </table>
      `;
    } else {
      const sorted = [...dList].sort((a, b) => sortFn(a, b, state.staffSort));
      tableHtml = `
        <table class="data-table">
          <thead>
            <tr>
              <th>Сотрудник (и Экзаменатор, и Проктор)</th>
              <th>Слотов как экзаменатор</th>
              <th>Слотов как проктор</th>
              <th>Всего уник. слотов</th>
              <th>Самопрокторинг</th>
              <th style="text-align:right">Действия</th>
            </tr>
          </thead>
          <tbody>
            ${sorted.length ? sorted.map((s) => `
              <tr class="${s.selfProctoringCount ? "row-critical" : ""}">
                <td><strong>${esc(s.name)}</strong></td>
                <td>${s.asExaminerSlots} сл. (${s.asExaminerEvents} пот.)</td>
                <td>${s.asProctorSlots} сл. (${s.asProctorEvents} пот.)</td>
                <td><strong>${s.totalSlots}</strong></td>
                <td>${s.selfProctoringCount ? `<span class="pill pill-critical">КОНФЛИКТ: ${s.selfProctoringCount}</span>` : `<span class="pill pill-ok">Норма</span>`}</td>
                <td style="text-align:right;white-space:nowrap">
                  <button type="button" class="btn btn-ghost btn-sm" data-staff-cal="examiner" data-staff-name="${esc(s.name)}">Как экзам.</button>
                  <button type="button" class="btn btn-secondary btn-sm" data-staff-cal="proctor" data-staff-name="${esc(s.name)}">Как проктор</button>
                </td>
              </tr>
            `).join("") : `<tr><td colspan="6"><div class="empty-state">Сотрудников с совмещением ролей не найдено</div></td></tr>`}
          </tbody>
        </table>
      `;
    }

    panel.innerHTML = `
      <div class="table-toolbar">
        <div class="segmented">
          <button type="button" class="${state.staffSubTab === "proctors" ? "active" : ""}" data-staff-sub="proctors">Прокторы (${state.analysis.proctorStats.length})</button>
          <button type="button" class="${state.staffSubTab === "examiners" ? "active" : ""}" data-staff-sub="examiners">Экзаменаторы (${state.analysis.examinerStats.length})</button>
          <button type="button" class="${state.staffSubTab === "dual" ? "active" : ""}" data-staff-sub="dual">Совмещение ролей (${state.analysis.dualRoleStats.length})</button>
        </div>

        <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap">
          <input type="text" id="staffSearchInput" value="${esc(state.staffSearch)}" placeholder="Поиск по ФИО..." style="height:34px;padding:0 10px;border:1px solid var(--border);border-radius:6px;background:var(--bg-elevated);color:var(--text);font-family:inherit;font-size:12.5px;min-width:220px" />
          <select id="staffSortSelect" style="height:34px;padding:0 10px;border:1px solid var(--border);border-radius:6px;background:var(--bg-elevated);color:var(--text);font-family:inherit;font-size:12.5px">
            <option value="conflicts" ${state.staffSort === "conflicts" ? "selected" : ""}>Сначала с конфликтами</option>
            <option value="slots" ${state.staffSort === "slots" ? "selected" : ""}>По кол-ву слотов</option>
            <option value="students" ${state.staffSort === "students" ? "selected" : ""}>По кол-ву студентов</option>
            <option value="name" ${state.staffSort === "name" ? "selected" : ""}>По алфавиту (А–Я)</option>
          </select>
        </div>
      </div>

      <div class="data-table-wrap">${tableHtml}</div>
    `;

    panel.querySelectorAll("[data-staff-sub]").forEach((b) => {
      b.addEventListener("click", () => {
        state.staffSubTab = b.dataset.staffSub;
        renderStaffTab();
      });
    });

    const searchInp = document.getElementById("staffSearchInput");
    searchInp.addEventListener("input", () => {
      state.staffSearch = searchInp.value;
      const pos = searchInp.selectionStart;
      renderStaffTab();
      const restored = document.getElementById("staffSearchInput");
      if (restored) {
        restored.focus();
        restored.setSelectionRange(pos, pos);
      }
    });

    document.getElementById("staffSortSelect").addEventListener("change", (e) => {
      state.staffSort = e.target.value;
      renderStaffTab();
    });

    panel.querySelectorAll("[data-staff-cal]").forEach((b) => {
      b.addEventListener("click", () => jumpToCalendarWithFilter(b.dataset.staffCal, b.dataset.staffName));
    });
  }

  // ---------- TAB 5: Full Exam Registry ----------
  function renderRegistryTab() {
    const panel = document.getElementById("panel-registry");
    const col = state.regSortCol;
    const dir = state.regSortDir === "asc" ? 1 : -1;

    const sevRank = { critical: 0, error: 1, warning: 2, ok: 3 };

    const sorted = [...state.filteredEvents].sort((a, b) => {
      if (col === "severity") return (sevRank[a.severity] - sevRank[b.severity]) * dir;
      if (col === "students") return (a.students - b.students) * dir;
      if (col === "dateIso") {
        const dCmp = (a.dateIso || "").localeCompare(b.dateIso || "");
        if (dCmp !== 0) return dCmp * dir;
        return (a.time || "").localeCompare(b.time || "") * dir;
      }
      return String(a[col] || "").localeCompare(String(b[col] || ""), "ru") * dir;
    });

    const total = sorted.length;
    const pageSize = state.regPageSize === 0 ? total || 1 : state.regPageSize;
    const totalPages = Math.max(1, Math.ceil(total / pageSize));
    if (state.regPage > totalPages) state.regPage = totalPages;
    const startIdx = (state.regPage - 1) * pageSize;
    const pageRows = sorted.slice(startIdx, startIdx + pageSize);

    const sortArrow = (c) => (state.regSortCol === c ? (state.regSortDir === "asc" ? " ▲" : " ▼") : "");

    panel.innerHTML = `
      <div class="table-toolbar">
        <div class="card-subtitle">Клик по любой строке открывает полную карточку события и подробное описание ошибок.</div>
        <div style="display:flex;gap:8px;align-items:center;flex-wrap:wrap">
          <label class="online-toggle">
            <input type="checkbox" id="regCompactToggle" ${state.regCompact ? "checked" : ""} />
            <span>Компактный вид</span>
          </label>
          <select id="regPageSizeSel" style="height:32px;padding:0 8px;border:1px solid var(--border);border-radius:6px;background:var(--bg-elevated);color:var(--text);font-family:inherit;font-size:12.5px">
            <option value="50" ${state.regPageSize === 50 ? "selected" : ""}>По 50 строк</option>
            <option value="100" ${state.regPageSize === 100 ? "selected" : ""}>По 100 строк</option>
            <option value="0" ${state.regPageSize === 0 ? "selected" : ""}>Показать все (${total})</option>
          </select>
        </div>
      </div>

      <div class="data-table-wrap">
        <table class="data-table ${state.regCompact ? "compact" : ""}">
          <thead>
            <tr>
              <th class="sortable" data-sort="severity">Контроль${sortArrow("severity")}</th>
              <th class="sortable" data-sort="dateIso">Дата / время${sortArrow("dateIso")}</th>
              <th class="sortable" data-sort="room">Аудитория${sortArrow("room")}</th>
              <th class="sortable" data-sort="discipline">Дисциплина и отдел${sortArrow("discipline")}</th>
              <th class="sortable" data-sort="stream">Поток / Язык / Курс${sortArrow("stream")}</th>
              <th class="sortable" data-sort="examiner">Экзаменатор${sortArrow("examiner")}</th>
              <th class="sortable" data-sort="proctorRaw">Проктор${sortArrow("proctorRaw")}</th>
              <th class="sortable" data-sort="formatCanonical">Форма${sortArrow("formatCanonical")}</th>
              <th class="sortable" data-sort="students">Студ.${sortArrow("students")}</th>
              <th>Образовательные программы</th>
            </tr>
          </thead>
          <tbody>
            ${pageRows.length ? pageRows.map((ev) => {
              const statusBadges = ev.issues.length
                ? ev.issues.slice(0, 2).map((i) => `<span class="pill pill-${i.severity}">${esc(i.label)}</span>`).join(" ") +
                  (ev.issues.length > 2 ? ` <span class="pill pill-muted">+${ev.issues.length - 2}</span>` : "")
                : ev.hasOnlineNoProctor
                  ? `<span class="pill pill-ok">Норма</span> <span class="pill pill-muted">Онлайн</span>`
                  : `<span class="pill pill-ok">Норма</span>`;

              return `
                <tr class="row-clickable ${ev.hasCritical ? "row-critical" : ""}" data-event-id="${esc(ev.id)}">
                  <td style="min-width:165px">${statusBadges}</td>
                  <td style="white-space:nowrap"><strong>${esc(ev.dateDisplay)}</strong><div style="color:var(--text-muted)">${esc(ev.time)}</div></td>
                  <td style="min-width:140px"><strong>${esc(ev.roomShort)}</strong><div style="font-size:11px;color:var(--text-muted)">${esc(ev.building)}</div></td>
                  <td style="min-width:200px"><strong>${esc(ev.discipline)}</strong><div style="font-size:11px;color:var(--text-muted)">${esc(ev.department)}</div></td>
                  <td style="white-space:nowrap"><strong>${esc(ev.stream)}</strong><div style="font-size:11px;color:var(--text-muted)">${esc(ev.language)} • ${esc(ev.courseRaw || "—")} к.</div></td>
                  <td>${esc(ev.examiner || "—")}</td>
                  <td>${ev.proctorRaw ? esc(ev.proctorRaw) : ev.hasOnlineNoProctor ? `<span style="color:var(--text-muted)">Онлайн</span>` : `<span class="pill pill-error">Не назначен</span>`}</td>
                  <td>${ev.formatStatus === "valid" ? `<span class="pill pill-ok">${esc(ev.formatCanonical)}</span>` : `<span class="pill pill-error">${ev.formatStatus === "empty" ? "Пусто" : esc(ev.formatRaw)}</span>`}</td>
                  <td style="white-space:nowrap"><strong>${ev.students}</strong>${!ev.isOnline && ev.roomSlotStreamCount > 1 ? `<div style="font-size:11px;color:var(--text-muted)">ауд: ${ev.roomSlotTotalStudents}</div>` : ""}</td>
                  <td style="min-width:200px;font-size:11.5px;color:var(--text-secondary)">${esc(ev.programs.join("; "))}</td>
                </tr>
              `;
            }).join("") : `<tr><td colspan="10"><div class="empty-state">Нет событий по заданным фильтрам</div></td></tr>`}
          </tbody>
        </table>
      </div>

      <div class="pagination-bar">
        <div>Показано ${total ? startIdx + 1 : 0}–${Math.min(total, startIdx + pageSize)} из ${total} записей</div>
        <div style="display:flex;gap:6px;align-items:center">
          <button type="button" class="btn btn-secondary btn-sm" id="regPrevPage" ${state.regPage <= 1 ? "disabled" : ""}>◀ Назад</button>
          <span>Стр. ${state.regPage} из ${totalPages}</span>
          <button type="button" class="btn btn-secondary btn-sm" id="regNextPage" ${state.regPage >= totalPages ? "disabled" : ""}>Вперед ▶</button>
        </div>
      </div>
    `;

    panel.querySelectorAll("th.sortable").forEach((th) => {
      th.addEventListener("click", () => {
        const c = th.dataset.sort;
        if (state.regSortCol === c) state.regSortDir = state.regSortDir === "asc" ? "desc" : "asc";
        else { state.regSortCol = c; state.regSortDir = "asc"; }
        renderRegistryTab();
      });
    });

    document.getElementById("regCompactToggle").addEventListener("change", (e) => {
      state.regCompact = e.target.checked;
      renderRegistryTab();
    });

    document.getElementById("regPageSizeSel").addEventListener("change", (e) => {
      state.regPageSize = parseInt(e.target.value, 10);
      state.regPage = 1;
      renderRegistryTab();
    });

    document.getElementById("regPrevPage").addEventListener("click", () => {
      if (state.regPage > 1) { state.regPage--; renderRegistryTab(); }
    });
    document.getElementById("regNextPage").addEventListener("click", () => {
      if (state.regPage < totalPages) { state.regPage++; renderRegistryTab(); }
    });

    panel.querySelectorAll("tr[data-event-id]").forEach((tr) => {
      tr.addEventListener("click", () => openEventModal(tr.dataset.eventId));
    });
  }

  // ---------- TAB 6: Printable Schedule Sheet ----------
  function renderDayPrintTable(day, includeBuildingCol) {
    let rowsHtml = "";
    const colSpanTotal = includeBuildingCol ? 8 : 7;

    day.slots.forEach((slot, sIdx) => {
      slot.buildings.forEach((bldgBlock, bIdx) => {
        let isFirstRowOfBldg = true;
        bldgBlock.rooms.forEach((room) => {
          room.items.forEach((item, iIdx) => {
            const trClasses = [];
            if (sIdx > 0 && bIdx === 0 && iIdx === 0 && room === bldgBlock.rooms[0]) {
              trClasses.push("print-slot-sep");
            }

            let cells = "";
            if (isFirstRowOfBldg) {
              cells += `<td class="pt-time" rowspan="${bldgBlock.rowCount}">${esc(slot.time)}</td>`;
              if (includeBuildingCol) {
                cells += `<td class="pt-bldg" rowspan="${bldgBlock.rowCount}">${esc(bldgBlock.building)}</td>`;
              }
              isFirstRowOfBldg = false;
            }

            if (iIdx === 0) {
              const showRoomTotal = room.items.length > 1 || room.roomStreamCount > 1;
              cells += `<td class="pt-room" rowspan="${room.items.length}">
                <strong>${esc(room.roomShort)}</strong>
                ${showRoomTotal ? `<div class="pt-sub">всего ${room.roomTotalStudents} ст.</div>` : ""}
              </td>`;
            }

            let discSub = "";
            if (state.printCollapseStreams) {
              if (item.streamCount > 1) {
                const langsShort = item.languages.map((l) => l.replace(" отделение", "")).join("/");
                discSub = `<div class="pt-sub">${item.streamCount} пот. • ${esc(langsShort)}</div>`;
              } else {
                const langShort = item.languages.map((l) => l.replace(" отделение", "")).join("/");
                const crs = item.courses.length ? ` • ${item.courses.join(",")} к.` : "";
                discSub = `<div class="pt-sub">${esc(item.streams[0] || "")}${langShort ? ` • ${esc(langShort)}` : ""}${crs}</div>`;
              }
            } else {
              const langShort = item.languages.map((l) => l.replace(" отделение", "")).join("/");
              const crs = item.courses.length ? ` • ${item.courses.join(",")} к.` : "";
              discSub = `<div class="pt-sub">${esc(item.streams[0] || "")}${langShort ? ` • ${esc(langShort)}` : ""}${crs}</div>`;
            }

            const procHtml = item.proctorRaw ? esc(item.proctorRaw) : `<span class="pt-empty">—</span>`;
            const fmtHtml = item.formatStatus === "valid" ? esc(item.formatCanonical) : `<span class="pt-empty">—</span>`;

            cells += `
              <td>
                <div class="pt-disc-name">${esc(item.discipline)}</div>
                ${discSub}
              </td>
              <td>${esc(item.examiner || "—")}</td>
              <td>${procHtml}</td>
              <td class="pt-fmt">${fmtHtml}</td>
              <td class="pt-stud">${item.students}</td>
            `;

            rowsHtml += `<tr class="${trClasses.join(" ")}">${cells}</tr>`;
          });
        });
      });
    });

    if (!rowsHtml) {
      rowsHtml = `<tr><td colspan="${colSpanTotal}" class="pt-empty">Нет событий</td></tr>`;
    }

    return `
      <div class="print-table-wrap">
        <table class="print-table">
          <thead>
            <tr>
              <th>Время</th>
              ${includeBuildingCol ? "<th>Корпус</th>" : ""}
              <th>Аудитория</th>
              <th>Дисциплина</th>
              <th>Экзаменатор</th>
              <th>Проктор</th>
              <th>Форма</th>
              <th style="text-align:right">Студ.</th>
            </tr>
          </thead>
          <tbody>${rowsHtml}</tbody>
        </table>
      </div>
    `;
  }

  function buildPrintFilterPills() {
    const f = state.filters;
    const pills = [];
    const fmtIso = (iso) => {
      const p = String(iso || "").split("-");
      return p.length === 3 ? `${p[2]}.${p[1]}.${p[0]}` : iso;
    };

    if (f.dateFrom || f.dateTo) {
      pills.push(`Даты: ${f.dateFrom ? fmtIso(f.dateFrom) : "…"} — ${f.dateTo ? fmtIso(f.dateTo) : "…"}`);
    } else {
      pills.push(`Период: ${getPeriodLabel()}`);
    }
    if (f.buildings.length) pills.push(`Корпуса: ${f.buildings.join(", ")}`);
    if (f.rooms.length) pills.push(`Аудитории: ${f.rooms.join(", ")}`);
    if (f.department) pills.push(`Отдел: ${f.department}`);
    if (f.discipline) pills.push(`Дисциплина: ${f.discipline}`);
    if (f.examiner) pills.push(`Экзаменатор: ${f.examiner}`);
    if (f.proctor) pills.push(`Проктор: ${f.proctor === "__NONE__" ? "Без проктора" : f.proctor}`);
    if (f.program) pills.push(`ОП: ${f.program}`);
    if (f.course) pills.push(`Курс: ${f.course}`);
    if (f.language) pills.push(`Отделение: ${f.language}`);
    if (f.search) pills.push(`Поиск: «${f.search}»`);
    return pills;
  }

  function renderPrintTab() {
    const panel = document.getElementById("panel-print");
    const isBldgBreak = state.printPageBreak === "building";
    const schedule = E.buildPrintableSchedule(state.filteredEvents, {
      collapseStreams: state.printCollapseStreams,
      groupByBuildingFirst: isBldgBreak
    });

    const filterSummaryList = buildPrintFilterPills();
    let contentHtml = "";

    if (!schedule.totalEvents) {
      contentHtml = `<div class="empty-state"><div class="empty-state-ico">🖨</div>Нет экзаменов для печати по выбранным фильтрам. Измените период или сбросьте фильтры.</div>`;
    } else if (!isBldgBreak) {
      contentHtml = schedule.days
        .map((day, idx) => {
          const breakCls = state.printPageBreak === "day" && idx > 0 ? "print-page-break" : "";
          return `
            <div class="print-section-block ${breakCls}">
              <div class="print-day-header">
                <span>📅 ${esc(day.dateHuman)}</span>
                <span class="print-day-meta">${day.totalStreams} пот. • ${day.uniqueRoomsCount} ауд. • ${day.totalStudents.toLocaleString("ru-RU")} студ.</span>
              </div>
              ${renderDayPrintTable(day, true)}
            </div>
          `;
        })
        .join("");
    } else {
      contentHtml = schedule.buildings
        .map((bldg, idx) => {
          const breakCls = idx > 0 ? "print-page-break" : "";
          return `
            <div class="print-section-block ${breakCls}">
              <div class="print-bldg-banner">
                <span>🏢 ${esc(bldg.building)}</span>
                <span class="print-day-meta">${bldg.daysCount} дн. • ${bldg.totalStreams} пот. • ${bldg.totalStudents.toLocaleString("ru-RU")} студ.</span>
              </div>
              ${bldg.days
                .map(
                  (day) => `
                  <div class="print-section-block">
                    <div class="print-day-header">
                      <span>📅 ${esc(day.dateHuman)}</span>
                      <span class="print-day-meta">${day.totalStreams} пот. • ${day.uniqueRoomsCount} ауд. • ${day.totalStudents.toLocaleString("ru-RU")} студ.</span>
                    </div>
                    ${renderDayPrintTable(day, false)}
                  </div>
                `
                )
                .join("")}
            </div>
          `;
        })
        .join("");
    }

    panel.innerHTML = `
      <div class="print-toolbar">
        <div class="print-toolbar-left">
          <div class="segmented" role="group" aria-label="Разрывы страниц при печати">
            <button type="button" class="${state.printPageBreak === "none" ? "active" : ""}" data-print-break="none">Подряд</button>
            <button type="button" class="${state.printPageBreak === "day" ? "active" : ""}" data-print-break="day">Новый лист на день</button>
            <button type="button" class="${state.printPageBreak === "building" ? "active" : ""}" data-print-break="building">Новый лист на корпус</button>
          </div>

          <label class="online-toggle" title="Объединить потоки одной дисциплины в одной аудитории и просуммировать количество студентов">
            <input type="checkbox" id="printCollapseToggle" ${state.printCollapseStreams ? "checked" : ""} />
            <span>Схлопывать одноименные потоки</span>
          </label>
        </div>

        <div class="print-toolbar-right">
          <button type="button" id="btnPrintOpenFilters" class="btn btn-secondary">⚙ Фильтры корпусов и аудиторий</button>
          <button type="button" id="btnPrintNow" class="btn btn-primary" ${schedule.totalEvents === 0 ? "disabled" : ""}>🖨 Печать / PDF</button>
        </div>
      </div>

      <div class="print-sheet">
        <div class="print-doc-header">
          <div>
            <h2 class="print-doc-title">Расписание экзаменов — печатная ведомость</h2>
            <div class="print-doc-subtitle">${esc(state.meta.title || "")}${state.meta.exportDateDisplay ? ` • Выгрузка от ${esc(state.meta.exportDateDisplay)}` : ""}</div>
            <div class="print-doc-filters">
              ${filterSummaryList.map((t) => `<span class="pill pill-muted">${esc(t)}</span>`).join("")}
            </div>
          </div>
          <div class="print-doc-totals">
            <div>Дней: <strong>${schedule.totalDays}</strong> • Корпусов: <strong>${schedule.totalBuildings}</strong></div>
            <div>Потоков: <strong>${schedule.totalEvents}</strong> • Студентов: <strong>${schedule.totalStudents.toLocaleString("ru-RU")}</strong></div>
          </div>
        </div>

        ${contentHtml}
      </div>
    `;

    panel.querySelectorAll("[data-print-break]").forEach((btn) => {
      btn.addEventListener("click", () => {
        state.printPageBreak = btn.dataset.printBreak;
        renderPrintTab();
      });
    });

    document.getElementById("printCollapseToggle").addEventListener("change", (e) => {
      state.printCollapseStreams = e.target.checked;
      renderPrintTab();
    });

    document.getElementById("btnPrintOpenFilters").addEventListener("click", () => {
      const row = document.getElementById("extraFiltersRow");
      const toggleBtn = document.getElementById("btnToggleMoreFilters");
      if (row.classList.contains("collapsed")) {
        row.classList.remove("collapsed");
        toggleBtn.querySelector("span").textContent = "Свернуть фильтры";
        toggleBtn.querySelector(".chev").textContent = "▴";
      }
      document.querySelector(".filter-panel").scrollIntoView({ behavior: "smooth", block: "start" });
    });

    document.getElementById("btnPrintNow").addEventListener("click", () => {
      window.print();
    });
  }

  // ---------- Modals ----------
  function openEventModal(eventId) {
    const ev = state.analysis.events.find((e) => e.id === eventId);
    if (!ev) return;

    const modal = document.getElementById("detailModal");
    document.getElementById("modalTitle").textContent = ev.discipline;
    document.getElementById("modalSubtitle").textContent = `${ev.stream} • ${E.formatDateHuman(ev.dateIso)} в ${ev.time}`;

    const issuesBlock = ev.issues.length
      ? `<div>
          <div class="detail-label" style="margin-bottom:6px">Выявленные замечания (${ev.issues.length})</div>
          <div class="issue-list">
            ${ev.issues.map((i) => `
              <div class="issue-card sev-${i.severity}" style="padding:9px 12px">
                <div style="font-weight:700;margin-bottom:2px"><span class="pill pill-${i.severity}">${esc(i.label)}</span></div>
                <div style="font-size:12.5px;color:var(--text-secondary)">${esc(i.detail)}</div>
              </div>
            `).join("")}
          </div>
        </div>`
      : `<div class="pill pill-ok" style="align-self:flex-start">✅ Замечаний по контролю не выявлено</div>`;

    document.getElementById("modalBody").innerHTML = `
      ${issuesBlock}
      <div class="detail-grid">
        <div class="detail-item"><div class="detail-label">Дата и время</div><div class="detail-value">${esc(ev.dateDisplay)} • ${esc(ev.time)}</div></div>
        <div class="detail-item"><div class="detail-label">Аудитория</div><div class="detail-value">${esc(ev.room || "—")}${!ev.isOnline && ev.roomSlotStreamCount > 1 ? ` <span class="pill pill-muted">всего ${ev.roomSlotTotalStudents} ст. (${ev.roomSlotStreamCount} пот.)</span>` : ""}</div></div>
        <div class="detail-item"><div class="detail-label">Экзаменатор</div><div class="detail-value">${esc(ev.examiner || "—")}</div></div>
        <div class="detail-item"><div class="detail-label">Проктор</div><div class="detail-value">${ev.proctorRaw ? esc(ev.proctorRaw) : `<span class="pill pill-error">Не назначен</span>`}</div></div>
        <div class="detail-item"><div class="detail-label">Отдел / Факультет</div><div class="detail-value">${esc(ev.department)}</div></div>
        <div class="detail-item"><div class="detail-label">Форма проведения</div><div class="detail-value">${ev.formatStatus === "valid" ? `<span class="pill pill-ok">${esc(ev.formatCanonical)}</span>` : `<span class="pill pill-error">${esc(ev.formatCanonical)}</span>`}</div></div>
        <div class="detail-item"><div class="detail-label">Поток / Язык / Курс</div><div class="detail-value">${esc(ev.stream)} • ${esc(ev.language)} • Курс: ${esc(ev.courseRaw || "—")}</div></div>
        <div class="detail-item"><div class="detail-label">Количество обучающихся</div><div class="detail-value">${ev.students} чел.</div></div>
        <div class="detail-item full"><div class="detail-label">Образовательные программы (${ev.programs.length})</div><div class="detail-value" style="font-weight:500">${ev.programs.length ? ev.programs.map((p) => `<span class="pill pill-muted" style="margin:2px 4px 2px 0">${esc(p)}</span>`).join("") : "—"}</div></div>
      </div>
    `;

    document.getElementById("modalFooter").innerHTML = `
      ${ev.examiner ? `<button type="button" class="btn btn-secondary btn-sm" id="modFilterExam">📅 Экзаменатор в календаре</button>` : ""}
      ${ev.proctors.length ? `<button type="button" class="btn btn-secondary btn-sm" id="modFilterProc">📅 Проктор в календаре</button>` : ""}
      <button type="button" class="btn btn-primary btn-sm" id="modOpenCalDay">Открыть день в календаре</button>
    `;

    const fEx = document.getElementById("modFilterExam");
    if (fEx) fEx.addEventListener("click", () => { closeModal(); jumpToCalendarWithFilter("examiner", ev.examiner); });
    const fPr = document.getElementById("modFilterProc");
    if (fPr) fPr.addEventListener("click", () => { closeModal(); jumpToCalendarWithFilter("proctor", ev.proctors[0]); });
    document.getElementById("modOpenCalDay").addEventListener("click", () => { closeModal(); jumpToCalendarDate(ev.dateIso); });

    modal.hidden = false;
  }

  function openRoomSlotModal(dateIso, time, roomName) {
    const list = state.analysis.events.filter((e) => e.dateIso === dateIso && e.time === time && e.room === roomName);
    if (!list.length) return;
    const tot = list.reduce((s, e) => s + e.students, 0);

    const modal = document.getElementById("detailModal");
    document.getElementById("modalTitle").textContent = `🏛 ${roomName}`;
    document.getElementById("modalSubtitle").textContent = `${E.formatDateHuman(dateIso)} • Слот ${time} • ${list.length} потоков • Всего ${tot} студентов`;

    document.getElementById("modalBody").innerHTML = list.map((ev) => renderEventCard(ev)).join("");
    document.getElementById("modalBody").querySelectorAll("[data-event-id]").forEach((el) => {
      el.addEventListener("click", () => openEventModal(el.dataset.eventId));
    });

    document.getElementById("modalFooter").innerHTML = `
      <button type="button" class="btn btn-secondary btn-sm" id="modFilterRoom">Фильтр по аудитории</button>
      <button type="button" class="btn btn-primary btn-sm" id="modOpenDay">Открыть день в календаре</button>
    `;
    document.getElementById("modFilterRoom").addEventListener("click", () => {
      closeModal();
      setFilter("rooms", [roomName], { autoAdjustCalendar: true });
    });
    document.getElementById("modOpenDay").addEventListener("click", () => {
      closeModal();
      jumpToCalendarDate(dateIso);
    });

    modal.hidden = false;
  }

  function closeModal() {
    document.getElementById("detailModal").hidden = true;
  }

  // ---------- Excel File Upload & Export ----------
  function handleExcelFile(file) {
    if (!file) return;
    if (typeof window.XLSX === "undefined") {
      showToast("Библиотека SheetJS (vendor/xlsx.full.min.js) не загружена.", "danger");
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
        // Fallback to file.lastModified if filename did not contain an export date
        if (!parsed.meta.exportDateDisplay && file.lastModified) {
          const dt = new Date(file.lastModified);
          const p2 = (n) => (n < 10 ? "0" + n : String(n));
          parsed.meta.exportDateDisplay = `${p2(dt.getDate())}.${p2(dt.getMonth() + 1)}.${dt.getFullYear()} ${p2(dt.getHours())}:${p2(dt.getMinutes())}`;
          parsed.meta.exportDateIso = dt.toISOString();
          parsed.meta.exportDateSource = "lastModified";
        }
        loadDataset(parsed, true);
        showToast(`Загружен локальный файл «${file.name}»: ${parsed.events.length} экзаменов.`, "ok");
      } catch (err) {
        console.error(err);
        showToast(`Ошибка чтения файла: ${err.message}`, "danger");
      }
    };
    reader.readAsArrayBuffer(file);
  }

  function exportErrorReport() {
    if (typeof window.XLSX === "undefined") {
      showToast("Библиотека SheetJS не найдена.", "danger");
      return;
    }
    const reportMeta = Object.assign({}, state.meta, { periodLabel: getPeriodLabel() });
    const wb = E.buildErrorReportWorkbook(state.analysis, reportMeta, window.XLSX);
    const periodSlug = state.selectedMonth === "__ALL__" ? "все_месяцы" : state.selectedMonth;
    window.XLSX.writeFile(wb, `Отчет_ошибок_расписания_АУНГ_${periodSlug}.xlsx`);
    showToast(`Отчет об ошибках (${getPeriodLabel()}) сформирован и скачан.`, "ok");
  }

  function exportFilteredTable() {
    if (typeof window.XLSX === "undefined") {
      showToast("Библиотека SheetJS не найдена.", "danger");
      return;
    }
    const wb = E.buildFilteredTableWorkbook(state.filteredEvents, state.meta, window.XLSX);
    const periodSlug = state.selectedMonth === "__ALL__" ? "все_месяцы" : state.selectedMonth;
    window.XLSX.writeFile(wb, `Реестр_экзаменов_АУНГ_${periodSlug}.xlsx`);
    showToast(`Экспортировано ${state.filteredEvents.length} записей (${getPeriodLabel()}) в Excel.`, "ok");
  }

  // ---------- Theme ----------
  function initTheme() {
    const saved = localStorage.getItem("aogu_exam_theme") || "light";
    applyTheme(saved);
  }
  function applyTheme(theme) {
    document.documentElement.setAttribute("data-theme", theme);
    document.getElementById("btnThemeToggle").textContent = theme === "dark" ? "☀️" : "🌙";
    try { localStorage.setItem("aogu_exam_theme", theme); } catch (_) {}
  }

  // ---------- Bootstrap ----------
  function init() {
    initTheme();

    // Initialize searchable comboboxes
    combos.examiner = createCombobox("combo-examiner", "examiner", "Все экзаменаторы");
    combos.proctor = createCombobox("combo-proctor", "proctor", "Все прокторы", {
      value: "__NONE__",
      label: "— Без проктора —"
    });
    combos.discipline = createCombobox("combo-discipline", "discipline", "Все дисциплины");
    combos.program = createCombobox("combo-program", "program", "Все программы");
    combos.buildings = createMultiCombobox("combo-buildings", "buildings", "Все корпуса");
    combos.room = createMultiCombobox("combo-room", "rooms", "Все аудитории");

    // Topbar listeners
    document.getElementById("btnThemeToggle").addEventListener("click", () => {
      const cur = document.documentElement.getAttribute("data-theme");
      applyTheme(cur === "dark" ? "light" : "dark");
    });

    document.getElementById("excelFileInput").addEventListener("change", (e) => {
      if (e.target.files && e.target.files[0]) {
        handleExcelFile(e.target.files[0]);
        e.target.value = "";
      }
    });

    document.getElementById("btnResetBaseline").addEventListener("click", () => {
      loadPublishedDataset(true);
    });

    document.getElementById("btnExportErrors").addEventListener("click", exportErrorReport);
    document.getElementById("btnExportTable").addEventListener("click", exportFilteredTable);

    document.getElementById("toggleOnlineProctor").addEventListener("change", (e) => {
      state.includeOnlineProctor = e.target.checked;
      runAnalysis();
      recomputeFiltered(false);
      renderAll();
    });

    const roomCheckEl = document.getElementById("toggleRoomConflictCheck");
    if (roomCheckEl) {
      roomCheckEl.addEventListener("change", (e) => {
        state.checkRoomDisciplineConflict = e.target.checked;
        runAnalysis();
        recomputeFiltered(false);
        renderAll();
      });
    }

    // Global Drag & Drop
    let dragCounter = 0;
    const dropOverlay = document.getElementById("dropOverlay");
    window.addEventListener("dragenter", (e) => {
      if (e.dataTransfer && Array.from(e.dataTransfer.types).includes("Files")) {
        dragCounter++;
        dropOverlay.classList.add("active");
      }
    });
    window.addEventListener("dragleave", () => {
      dragCounter = Math.max(0, dragCounter - 1);
      if (dragCounter === 0) dropOverlay.classList.remove("active");
    });
    window.addEventListener("dragover", (e) => e.preventDefault());
    window.addEventListener("drop", (e) => {
      e.preventDefault();
      dragCounter = 0;
      dropOverlay.classList.remove("active");
      if (e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0]) {
        handleExcelFile(e.dataTransfer.files[0]);
      }
    });

    // Filter controls
    let searchTimer = null;
    document.getElementById("fSearch").addEventListener("input", (e) => {
      const val = e.target.value;
      document.getElementById("fSearchClear").hidden = !val;
      clearTimeout(searchTimer);
      searchTimer = setTimeout(() => {
        setFilter("search", val, { autoAdjustCalendar: true });
      }, 150);
    });
    document.getElementById("fSearchClear").addEventListener("click", () => setFilter("search", "", { autoAdjustCalendar: false }));

    ["Department", "Course", "Language", "Format", "Status"].forEach((name) => {
      const key = name.toLowerCase();
      document.getElementById(`f${name}`).addEventListener("change", (e) => {
        setFilter(key, e.target.value, { autoAdjustCalendar: true });
      });
    });

    const handleDateRangeChange = () => {
      const df = document.getElementById("fDateFrom").value;
      const dt = document.getElementById("fDateTo").value;
      state.filters.dateFrom = df;
      state.filters.dateTo = dt;
      state.regPage = 1;

      // Ensure global month slice covers the selected date range
      if ((df || dt) && state.selectedMonth !== "__ALL__") {
        const mFrom = df ? df.slice(0, 7) : "";
        const mTo = dt ? dt.slice(0, 7) : "";
        const outOfSlice =
          (mFrom && mFrom !== state.selectedMonth) ||
          (mTo && mTo !== state.selectedMonth);
        if (outOfSlice) {
          const sameSingleMonth = mFrom && mTo && mFrom === mTo && state.allMonths.some((m) => m.key === mFrom);
          const singleBoundMonth = !mFrom && mTo && state.allMonths.some((m) => m.key === mTo)
            ? mTo
            : !mTo && mFrom && state.allMonths.some((m) => m.key === mFrom)
              ? mFrom
              : "";
          const targetMonth = sameSingleMonth ? mFrom : singleBoundMonth || "__ALL__";
          setPeriod(targetMonth, true);
          return;
        }
      }

      syncFilterControls();
      recomputeFiltered(true);
      renderAll();
    };

    document.getElementById("fDateFrom").addEventListener("change", handleDateRangeChange);
    document.getElementById("fDateTo").addEventListener("change", handleDateRangeChange);
    document.getElementById("btnClearDateRange").addEventListener("click", () => {
      state.filters.dateFrom = "";
      state.filters.dateTo = "";
      state.regPage = 1;
      syncFilterControls();
      recomputeFiltered(false);
      renderAll();
    });

    document.getElementById("btnToggleMoreFilters").addEventListener("click", (e) => {
      const row = document.getElementById("extraFiltersRow");
      const collapsed = row.classList.toggle("collapsed");
      const btn = e.currentTarget;
      btn.querySelector("span").textContent = collapsed ? "Еще фильтры" : "Свернуть фильтры";
      btn.querySelector(".chev").textContent = collapsed ? "▾" : "▴";
    });

    document.getElementById("btnClearFilters").addEventListener("click", clearAllFilters);

    document.getElementById("activeChips").addEventListener("click", (e) => {
      const btn = e.target.closest("[data-clear-filter]");
      if (!btn) return;
      const key = btn.dataset.clearFilter;
      const val = btn.dataset.clearVal || "";
      if (Array.isArray(state.filters[key])) {
        setFilter(key, state.filters[key].filter((x) => x !== val), { autoAdjustCalendar: false });
      } else {
        setFilter(key, "", { autoAdjustCalendar: false });
      }
    });

    // Tab switching
    document.querySelectorAll(".tab-btn").forEach((b) => {
      b.addEventListener("click", () => switchTab(b.dataset.tab));
    });

    // Modal closing
    document.getElementById("modalCloseBtn").addEventListener("click", closeModal);
    document.getElementById("detailModal").addEventListener("click", (e) => {
      if (e.target.id === "detailModal") closeModal();
    });
    document.addEventListener("keydown", (e) => {
      if (e.key === "Escape") closeModal();
    });

    // Load published dataset (cache-busted over HTTP/HTTPS, synchronous fallback on file://)
    loadPublishedDataset(false);
  }

  function loadPublishedDataset(notify) {
    const fallback = () => {
      loadDataset(E.parseBaseline(window.EXAM_BASELINE_DATA), false);
      if (notify) showToast("Открыта опубликованная выгрузка.", "ok");
    };

    if (window.location.protocol === "http:" || window.location.protocol === "https:") {
      fetch(`./data/baseline-data.js?v=${Date.now()}`, { cache: "no-store" })
        .then((res) => {
          if (!res.ok) throw new Error(`HTTP ${res.status}`);
          return res.text();
        })
        .then((txt) => {
          const freshObj = E.deserializeBaselineJs(txt);
          window.EXAM_BASELINE_DATA = freshObj;
          loadDataset(E.parseBaseline(freshObj), false);
          if (notify) showToast("Загружена актуальная опубликованная выгрузка.", "ok");
        })
        .catch(() => fallback());
    } else {
      fallback();
    }
  }

  document.addEventListener("DOMContentLoaded", init);
})();
