(function (root, factory) {
  if (typeof module === "object" && module.exports) {
    module.exports = factory();
  } else {
    root.ExamEngine = factory();
  }
})(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  const ALLOWED_FORMATS = ["Письменный", "Тестирование"];
  const MONTH_NAMES_RU = [
    "Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
    "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь"
  ];
  const MONTH_NAMES_GEN_RU = [
    "января", "февраля", "марта", "апреля", "мая", "июня",
    "июля", "августа", "сентября", "октября", "ноября", "декабря"
  ];
  const MONTH_SHORT_RU = [
    "Янв", "Фев", "Мар", "Апр", "Май", "Июн",
    "Июл", "Авг", "Сен", "Окт", "Ноя", "Дек"
  ];

  function cleanText(val) {
    if (val === null || val === undefined) return "";
    return String(val)
      .replace(/[\r\n\t]+/g, " ")
      .replace(/\u00A0/g, " ")
      .replace(/\s{2,}/g, " ")
      .trim();
  }

  function normKey(val) {
    return cleanText(val).toLowerCase();
  }

  function pad2(n) {
    return n < 10 ? "0" + n : String(n);
  }

  function extractExportDateFromFilename(filename) {
    const name = cleanText(filename);
    if (!name) return null;

    // 1) YYYY-MM-DD-HH-MM-SS or YYYY-MM-DD_HH-MM-SS or YYYY-MM-DD HH.MM.SS (e.g. export-raspisanie_po_ekzamenam-2026-12-10-09-28-20.xlsx)
    let m = name.match(/(20\d{2})[-_.](\d{2})[-_.](\d{2})[-_. T](\d{2})[-_.:](\d{2})(?:[-_.:](\d{2}))?/);
    if (m) {
      const y = parseInt(m[1], 10);
      const mo = parseInt(m[2], 10);
      const d = parseInt(m[3], 10);
      const hh = parseInt(m[4], 10);
      const mm = parseInt(m[5], 10);
      const ss = m[6] !== undefined ? parseInt(m[6], 10) : null;
      if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31 && hh >= 0 && hh <= 23 && mm >= 0 && mm <= 59) {
        return {
          iso: `${y}-${pad2(mo)}-${pad2(d)}T${pad2(hh)}:${pad2(mm)}${ss !== null ? ":" + pad2(ss) : ""}`,
          display: `${pad2(d)}.${pad2(mo)}.${y} ${pad2(hh)}:${pad2(mm)}`,
          displayFull: `${pad2(d)}.${pad2(mo)}.${y} ${pad2(hh)}:${pad2(mm)}${ss !== null ? ":" + pad2(ss) : ""}`,
          source: "filename"
        };
      }
    }

    // 2) DD.MM.YYYY_HH-MM or DD-MM-YYYY HH:MM
    m = name.match(/(\d{2})[-_.](\d{2})[-_.](20\d{2})(?:[-_. T](\d{2})[-_.:](\d{2})(?:[-_.:](\d{2}))?)?/);
    if (m) {
      const d = parseInt(m[1], 10);
      const mo = parseInt(m[2], 10);
      const y = parseInt(m[3], 10);
      if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) {
        const hasTime = m[4] !== undefined && m[5] !== undefined;
        const hh = hasTime ? parseInt(m[4], 10) : 0;
        const mm = hasTime ? parseInt(m[5], 10) : 0;
        const ss = m[6] !== undefined ? parseInt(m[6], 10) : null;
        return {
          iso: hasTime
            ? `${y}-${pad2(mo)}-${pad2(d)}T${pad2(hh)}:${pad2(mm)}${ss !== null ? ":" + pad2(ss) : ""}`
            : `${y}-${pad2(mo)}-${pad2(d)}`,
          display: hasTime ? `${pad2(d)}.${pad2(mo)}.${y} ${pad2(hh)}:${pad2(mm)}` : `${pad2(d)}.${pad2(mo)}.${y}`,
          displayFull: hasTime
            ? `${pad2(d)}.${pad2(mo)}.${y} ${pad2(hh)}:${pad2(mm)}${ss !== null ? ":" + pad2(ss) : ""}`
            : `${pad2(d)}.${pad2(mo)}.${y}`,
          source: "filename"
        };
      }
    }

    // 3) YYYY-MM-DD only
    m = name.match(/(20\d{2})[-_.](\d{2})[-_.](\d{2})/);
    if (m) {
      const y = parseInt(m[1], 10);
      const mo = parseInt(m[2], 10);
      const d = parseInt(m[3], 10);
      if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) {
        return {
          iso: `${y}-${pad2(mo)}-${pad2(d)}`,
          display: `${pad2(d)}.${pad2(mo)}.${y}`,
          displayFull: `${pad2(d)}.${pad2(mo)}.${y}`,
          source: "filename"
        };
      }
    }

    return null;
  }

  function serializeBaselineJs(payload) {
    const cleanPayload = {
      sourceName: payload.sourceName || "Выгрузка Excel",
      exportDateDisplay: payload.exportDateDisplay || "",
      exportDateIso: payload.exportDateIso || "",
      publishedAt: payload.publishedAt || new Date().toISOString(),
      title: payload.title || "РАСПИСАНИЕ ЭКЗАМЕНОВ",
      headers: payload.headers || [],
      rows: payload.rows || []
    };
    return (
      "/* Актуальная выгрузка расписания экзаменов АУНГ (автогенерация) */\n" +
      "window.EXAM_BASELINE_DATA = " +
      JSON.stringify(cleanPayload) +
      ";\n"
    );
  }

  function deserializeBaselineJs(jsText) {
    if (!jsText || typeof jsText !== "string") {
      throw new Error("Пустой файл датасета.");
    }
    const marker = "window.EXAM_BASELINE_DATA";
    const idx = jsText.indexOf(marker);
    if (idx === -1) {
      throw new Error("Неверный формат файла данных (не найден window.EXAM_BASELINE_DATA).");
    }
    const eqIdx = jsText.indexOf("=", idx + marker.length);
    if (eqIdx === -1) {
      throw new Error("Неверный формат присваивания данных.");
    }
    let jsonPart = jsText.slice(eqIdx + 1).trim();
    if (jsonPart.endsWith(";")) jsonPart = jsonPart.slice(0, -1).trim();
    return JSON.parse(jsonPart);
  }

  function parseDateValue(val) {
    if (val === null || val === undefined || val === "") return null;

    if (val instanceof Date && !isNaN(val.getTime())) {
      const y = val.getFullYear();
      const m = val.getMonth() + 1;
      const d = val.getDate();
      return {
        iso: `${y}-${pad2(m)}-${pad2(d)}`,
        display: `${pad2(d)}.${pad2(m)}.${y}`,
        year: y,
        month: m,
        day: d,
        monthKey: `${y}-${pad2(m)}`
      };
    }

    if (typeof val === "number" && val > 20000 && val < 80000) {
      const utcMs = Date.UTC(1899, 11, 30) + Math.floor(val) * 86400000;
      const dt = new Date(utcMs);
      const y = dt.getUTCFullYear();
      const m = dt.getUTCMonth() + 1;
      const d = dt.getUTCDate();
      return {
        iso: `${y}-${pad2(m)}-${pad2(d)}`,
        display: `${pad2(d)}.${pad2(m)}.${y}`,
        year: y,
        month: m,
        day: d,
        monthKey: `${y}-${pad2(m)}`
      };
    }

    const s = cleanText(val);
    if (!s) return null;

    let m = s.match(/^(\d{1,2})[./-](\d{1,2})[./-](\d{4})$/);
    if (m) {
      const d = parseInt(m[1], 10);
      const mo = parseInt(m[2], 10);
      const y = parseInt(m[3], 10);
      if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) {
        return {
          iso: `${y}-${pad2(mo)}-${pad2(d)}`,
          display: `${pad2(d)}.${pad2(mo)}.${y}`,
          year: y,
          month: mo,
          day: d,
          monthKey: `${y}-${pad2(mo)}`
        };
      }
    }

    m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    if (m) {
      const y = parseInt(m[1], 10);
      const mo = parseInt(m[2], 10);
      const d = parseInt(m[3], 10);
      if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) {
        return {
          iso: `${y}-${pad2(mo)}-${pad2(d)}`,
          display: `${pad2(d)}.${pad2(mo)}.${y}`,
          year: y,
          month: mo,
          day: d,
          monthKey: `${y}-${pad2(mo)}`
        };
      }
    }

    return null;
  }

  function parseTimeValue(val) {
    if (val === null || val === undefined || val === "") return "";

    if (val instanceof Date && !isNaN(val.getTime())) {
      return `${pad2(val.getHours())}:${pad2(val.getMinutes())}`;
    }

    if (typeof val === "number") {
      const frac = val % 1;
      const totalMinutes = Math.round(frac * 24 * 60);
      const hh = Math.floor(totalMinutes / 60) % 24;
      const mm = totalMinutes % 60;
      return `${pad2(hh)}:${pad2(mm)}`;
    }

    const s = cleanText(val);
    const m = s.match(/^(\d{1,2})[:.](\d{2})(?::\d{2})?$/);
    if (m) {
      return `${pad2(parseInt(m[1], 10))}:${pad2(parseInt(m[2], 10))}`;
    }
    return s;
  }

  function parsePrograms(val) {
    const s = cleanText(val);
    if (!s) return [];
    // Split on ", " followed by an uppercase Cyrillic/Kazakh/Latin letter, preserving internal commas
    return s
      .split(/,\s+(?=[А-ЯЁӘІҢҒҮҰҚӨҺA-Z])/)
      .map(cleanText)
      .filter(Boolean);
  }

  function parseCourses(val) {
    const s = cleanText(val);
    if (!s) return [];
    const tokens = s
      .split(/[,;/\s]+/)
      .map(cleanText)
      .filter(Boolean);
    const uniq = Array.from(new Set(tokens));
    uniq.sort((a, b) => (parseInt(a, 10) || 99) - (parseInt(b, 10) || 99));
    return uniq;
  }

  function parseProctors(val) {
    const s = cleanText(val);
    if (!s) return [];
    return s
      .split(/[,;]+/)
      .map(cleanText)
      .filter(Boolean);
  }

  function parseRoom(val) {
    const room = cleanText(val);
    if (!room) {
      return {
        room: "",
        building: "Не указана",
        roomShort: "Не указана",
        isOnline: false
      };
    }
    if (/^онлайн$/i.test(room)) {
      return {
        room: "Онлайн",
        building: "Онлайн",
        roomShort: "Онлайн",
        isOnline: true
      };
    }
    const idx = room.indexOf(",");
    if (idx > 0) {
      return {
        room,
        building: cleanText(room.slice(0, idx)),
        roomShort: cleanText(room.slice(idx + 1)),
        isOnline: false
      };
    }
    return {
      room,
      building: "Прочие аудитории",
      roomShort: room,
      isOnline: false
    };
  }

  function parseFormat(val) {
    const raw = cleanText(val);
    if (!raw) {
      return {
        raw: "",
        canonical: "Не заполнено",
        status: "empty"
      };
    }
    const low = raw.toLowerCase();
    if (low === "письменный" || low === "письменно" || low === "письменная") {
      return { raw, canonical: "Письменный", status: "valid" };
    }
    if (low === "тестирование" || low === "тест" || low === "компьютерное тестирование") {
      return { raw, canonical: "Тестирование", status: "valid" };
    }
    return {
      raw,
      canonical: raw,
      status: "invalid"
    };
  }

  function parseStudentsCount(val) {
    if (typeof val === "number" && !isNaN(val)) return Math.max(0, Math.round(val));
    const s = cleanText(val).replace(/[^\d]/g, "");
    return s ? parseInt(s, 10) : 0;
  }

  function mapHeaderIndices(headerRow) {
    const idx = {
      module: -1,
      discipline: -1,
      department: -1,
      examiner: -1,
      proctor: -1,
      language: -1,
      stream: -1,
      course: -1,
      program: -1,
      format: -1,
      date: -1,
      time: -1,
      room: -1,
      students: -1
    };

    headerRow.forEach((cell, i) => {
      const h = normKey(cell);
      if (!h) return;
      if (idx.module === -1 && h.includes("модул")) idx.module = i;
      else if (idx.discipline === -1 && h.includes("дисциплин") && !h.includes("отдел") && !h.includes("кафедр")) idx.discipline = i;
      else if (idx.department === -1 && (h.includes("отдел") || h.includes("кафедр") || h.includes("факультет") || h.includes("институт") || h.includes("школ"))) idx.department = i;
      else if (idx.examiner === -1 && (h.includes("экзаменатор") || h.includes("преподават"))) idx.examiner = i;
      else if (idx.proctor === -1 && h.includes("проктор")) idx.proctor = i;
      else if (idx.language === -1 && h.includes("язык")) idx.language = i;
      else if (idx.stream === -1 && (h.includes("поток") || h.includes("групп"))) idx.stream = i;
      else if (idx.course === -1 && h.includes("курс")) idx.course = i;
      else if (idx.program === -1 && (h.includes("программ") || h.includes("специальн") || h.includes("оп"))) idx.program = i;
      else if (idx.format === -1 && (h.includes("форм") || h.includes("вид экзамен"))) idx.format = i;
      else if (idx.date === -1 && h.includes("дат")) idx.date = i;
      else if (idx.time === -1 && h.includes("врем")) idx.time = i;
      else if (idx.room === -1 && (h.includes("аудитор") || h.includes("кабинет") || h.includes("место"))) idx.room = i;
      else if (idx.students === -1 && (h.includes("кол-во") || h.includes("колич") || h.includes("обучающ") || h.includes("студент"))) idx.students = i;
    });

    const matchedCount = Object.values(idx).filter((v) => v !== -1).length;
    return { idx, matchedCount };
  }

  function isFooterRow(row) {
    const firstNonEmpty = row.map(cleanText).find(Boolean) || "";
    if (!firstNonEmpty) return false;
    return /^(директор|декан|менеджер|проректор|ректор|согласовано|утверждаю|исполнитель|подпись)/i.test(firstNonEmpty);
  }

  function normalizeRows(rows, headers, meta) {
    const { idx } = mapHeaderIndices(headers);
    const events = [];

    for (let r = 0; r < rows.length; r++) {
      const row = rows[r];
      if (!Array.isArray(row)) continue;
      if (isFooterRow(row)) continue;

      const get = (k) => (idx[k] !== -1 && idx[k] < row.length ? row[idx[k]] : "");

      const discipline = cleanText(get("discipline"));
      const dateObj = parseDateValue(get("date"));
      const stream = cleanText(get("stream"));

      // Skip empty or decorative rows
      if (!discipline && !dateObj && !stream) continue;
      if (!discipline && !dateObj) continue;

      const moduleName = cleanText(get("module"));
      const department = cleanText(get("department")) || "Не указан";
      const examiner = cleanText(get("examiner"));
      const proctorRaw = cleanText(get("proctor"));
      const proctors = parseProctors(proctorRaw);
      const language = cleanText(get("language")) || "Не указано";
      const courseRaw = cleanText(get("course"));
      const courses = parseCourses(courseRaw);
      const programRaw = cleanText(get("program"));
      const programs = parsePrograms(programRaw);
      const formatInfo = parseFormat(get("format"));
      const time = parseTimeValue(get("time")) || "—";
      const roomInfo = parseRoom(get("room"));
      const students = parseStudentsCount(get("students"));

      const id = `ev_${r + 1}`;
      const slotKey = `${dateObj ? dateObj.iso : "no-date"}|${time}`;

      events.push({
        id,
        rowNumber: r + 1,
        module: moduleName,
        discipline,
        department,
        examiner,
        proctorRaw,
        proctors,
        language,
        stream,
        courseRaw,
        courses,
        programRaw,
        programs,
        formatRaw: formatInfo.raw,
        formatCanonical: formatInfo.canonical,
        formatStatus: formatInfo.status,
        dateIso: dateObj ? dateObj.iso : "",
        dateDisplay: dateObj ? dateObj.display : cleanText(get("date")),
        dateObj,
        monthKey: dateObj ? dateObj.monthKey : "",
        time,
        slotKey,
        room: roomInfo.room,
        building: roomInfo.building,
        roomShort: roomInfo.roomShort,
        isOnline: roomInfo.isOnline,
        students,
        searchBlob: [
          moduleName,
          discipline,
          department,
          examiner,
          proctorRaw,
          language,
          stream,
          courseRaw,
          programRaw,
          formatInfo.canonical,
          dateObj ? dateObj.display : "",
          time,
          roomInfo.room
        ]
          .join(" ")
          .toLowerCase()
      });
    }

    const extractedDate =
      (meta && meta.exportDateDisplay)
        ? {
            display: meta.exportDateDisplay,
            iso: meta.exportDateIso || "",
            source: meta.exportDateSource || "meta"
          }
        : extractExportDateFromFilename(meta && meta.sourceName);

    return {
      meta: {
        sourceName: (meta && meta.sourceName) || "Выгрузка Excel",
        title: (meta && meta.title) || "РАСПИСАНИЕ ЭКЗАМЕНОВ",
        exportDateDisplay: extractedDate ? extractedDate.display : "",
        exportDateIso: extractedDate ? extractedDate.iso : "",
        exportDateSource: extractedDate ? extractedDate.source : "",
        publishedAt: (meta && meta.publishedAt) || "",
        importedAt: new Date().toISOString(),
        rawRowCount: rows.length,
        eventCount: events.length
      },
      headers,
      rawRows: rows,
      events
    };
  }

  function parseWorkbook(workbook, sourceName, XLSX) {
    if (!workbook || !workbook.SheetNames || !workbook.SheetNames.length) {
      throw new Error("Файл Excel не содержит листов.");
    }
    const sheetName = workbook.SheetNames[0];
    const sheet = workbook.Sheets[sheetName];
    const aoa = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: true, defval: "" });

    let headerRowIdx = -1;
    let bestScore = 0;
    const scanLimit = Math.min(aoa.length, 30);

    for (let i = 0; i < scanLimit; i++) {
      const row = aoa[i];
      if (!Array.isArray(row)) continue;
      const { matchedCount } = mapHeaderIndices(row);
      if (matchedCount > bestScore && matchedCount >= 4) {
        bestScore = matchedCount;
        headerRowIdx = i;
      }
    }

    if (headerRowIdx === -1) {
      throw new Error(
        "Не удалось найти строку заголовков таблицы (ожидаются колонки «Наименование дисциплины», «Экзаменатор», «Проктор», «Дата сдачи экзамена» и др.)."
      );
    }

    let title = "";
    for (let i = 0; i < headerRowIdx; i++) {
      const joined = (aoa[i] || []).map(cleanText).filter(Boolean).join(" ");
      if (/расписание\s+экзамен/i.test(joined)) {
        title = joined;
        break;
      }
    }
    if (!title) {
      title = `Расписание экзаменов (${sourceName || sheetName})`;
    }

    const headers = aoa[headerRowIdx];
    const dataRows = aoa.slice(headerRowIdx + 1).filter((r) => {
      if (!Array.isArray(r) || isFooterRow(r)) return false;
      return r.some((cell) => cleanText(cell) !== "");
    });
    return normalizeRows(dataRows, headers, { sourceName: sourceName || sheetName, title });
  }

  function parseBaseline(baselineObj) {
    return normalizeRows(baselineObj.rows || [], baselineObj.headers || [], {
      sourceName: baselineObj.sourceName,
      title: baselineObj.title,
      exportDateDisplay: baselineObj.exportDateDisplay || "",
      exportDateIso: baselineObj.exportDateIso || "",
      publishedAt: baselineObj.publishedAt || ""
    });
  }

  function extractAvailableMonths(rawEvents) {
    const map = new Map();
    (rawEvents || []).forEach((ev) => {
      if (!ev.monthKey || !ev.dateObj) return;
      if (!map.has(ev.monthKey)) {
        map.set(ev.monthKey, {
          key: ev.monthKey,
          year: ev.dateObj.year,
          month: ev.dateObj.month,
          label: `${MONTH_NAMES_RU[ev.dateObj.month - 1]} ${ev.dateObj.year}`,
          shortLabel: `${MONTH_SHORT_RU[ev.dateObj.month - 1]} ${ev.dateObj.year}`,
          count: 0,
          students: 0
        });
      }
      const mObj = map.get(ev.monthKey);
      mObj.count++;
      mObj.students += ev.students || 0;
    });
    return Array.from(map.values()).sort((a, b) => a.key.localeCompare(b.key));
  }

  function analyzeSchedule(rawEvents, options) {
    const opts = Object.assign(
      { includeOnlineProctor: false, checkRoomDisciplineConflict: false },
      options || {}
    );

    // Clone base events so repeated analysis (e.g. toggling options) is pure
    const events = rawEvents.map((ev) =>
      Object.assign({}, ev, {
        issues: [],
        severity: "ok",
        hasCritical: false,
        hasProctorConflict: false,
        hasSelfProctoring: false,
        hasRoomConflict: false,
        hasRoomMultiDiscipline: false,
        hasMissingProctor: false,
        hasOnlineNoProctor: false,
        hasFormatError: false,
        hasWarning: false,
        hasAnyProblem: false,
        roomSlotTotalStudents: ev.students,
        roomSlotStreamCount: 1,
        roomSlotStreams: [ev.stream]
      })
    );

    const bySlotProctor = new Map();
    const bySlotRoom = new Map();

    events.forEach((ev) => {
      if (ev.dateIso && ev.time) {
        // Proctors index
        ev.proctors.forEach((p) => {
          const k = `${ev.slotKey}|${normKey(p)}`;
          if (!bySlotProctor.has(k)) bySlotProctor.set(k, { proctor: p, dateIso: ev.dateIso, dateDisplay: ev.dateDisplay, time: ev.time, events: [] });
          bySlotProctor.get(k).events.push(ev);
        });

        // Physical rooms index
        if (ev.room && !ev.isOnline) {
          const k = `${ev.slotKey}|${normKey(ev.room)}`;
          if (!bySlotRoom.has(k)) bySlotRoom.set(k, { room: ev.room, building: ev.building, roomShort: ev.roomShort, dateIso: ev.dateIso, dateDisplay: ev.dateDisplay, time: ev.time, events: [] });
          bySlotRoom.get(k).events.push(ev);
        }
      }
    });

    const issueGroups = {
      proctorConflicts: [],
      selfProctoring: [],
      roomConflicts: [],
      missingProctor: [],
      onlineNoProctor: [],
      formatErrors: [],
      roomProctorMismatches: []
    };

    // 1. Critical: Proctor assigned to 2+ different physical rooms at the same slot
    let pcIdx = 0;
    bySlotProctor.forEach((entry) => {
      const distinctRooms = Array.from(new Set(entry.events.map((e) => e.room || "Не указана")));
      if (distinctRooms.length >= 2) {
        pcIdx++;
        const groupId = `PC-${pcIdx}`;
        const detail = `Проктор ${entry.proctor} назначен одновременно в ${distinctRooms.length} аудитории (${distinctRooms.join(" и ")})`;
        issueGroups.proctorConflicts.push({
          id: groupId,
          code: "PROCTOR_DOUBLE_BOOKED",
          severity: "critical",
          person: entry.proctor,
          dateIso: entry.dateIso,
          dateDisplay: entry.dateDisplay,
          time: entry.time,
          rooms: distinctRooms,
          events: entry.events,
          detail
        });
        entry.events.forEach((ev) => {
          ev.hasCritical = true;
          ev.hasProctorConflict = true;
          ev.issues.push({
            code: "PROCTOR_DOUBLE_BOOKED",
            severity: "critical",
            label: "Конфликт проктора (2+ ауд.)",
            detail,
            groupId
          });
        });
      }
    });

    // 2. Critical: Self-proctoring (Examiner is assigned as Proctor on their OWN exam event)
    // Note: Being Examiner in Room A and Proctor in Room B at the same time is ALLOWED (examiner is not physically at their own exam).
    let spIdx = 0;
    events.forEach((ev) => {
      if (!ev.examiner || !ev.proctors.length) return;
      const examKey = normKey(ev.examiner);
      const matchedProctor = ev.proctors.find((p) => normKey(p) === examKey);
      if (matchedProctor) {
        spIdx++;
        const groupId = `SP-${spIdx}`;
        const detail = `${ev.examiner} указан одновременно экзаменатором и проктором на собственном экзамене (${ev.discipline}, ${ev.stream}, ${ev.room || "—"})`;
        issueGroups.selfProctoring.push({
          id: groupId,
          code: "SELF_PROCTORING",
          severity: "critical",
          person: ev.examiner,
          dateIso: ev.dateIso,
          dateDisplay: ev.dateDisplay,
          time: ev.time,
          event: ev,
          events: [ev],
          detail
        });
        ev.hasCritical = true;
        ev.hasSelfProctoring = true;
        ev.issues.push({
          code: "SELF_PROCTORING",
          severity: "critical",
          label: "Самопрокторинг (свой экзамен)",
          detail,
          groupId
        });
      }
    });

    // 3. Room slot totals, Critical room conflicts (different disciplines in same room), and Warnings (mismatched proctors in merged streams)
    let roomConfIdx = 0;
    let mismatchIdx = 0;
    bySlotRoom.forEach((entry) => {
      const totalStudents = entry.events.reduce((s, e) => s + e.students, 0);
      const streamList = entry.events.map((e) => e.stream).filter(Boolean);
      entry.events.forEach((ev) => {
        ev.roomSlotTotalStudents = totalStudents;
        ev.roomSlotStreamCount = entry.events.length;
        ev.roomSlotStreams = streamList;
      });

      const discMap = new Map();
      entry.events.forEach((ev) => {
        const dk = normKey(ev.discipline);
        if (!discMap.has(dk)) discMap.set(dk, ev.discipline);
      });
      const distinctDisciplines = Array.from(discMap.values());

      if (distinctDisciplines.length >= 2) {
        roomConfIdx++;
        const groupId = `RM-${roomConfIdx}`;
        const isErrorEnabled = Boolean(opts.checkRoomDisciplineConflict);
        const detail = `В аудитории «${entry.room}» одновременно стоят разные дисциплины: ${distinctDisciplines.join(" / ")} (всего ${totalStudents} студ.)`;
        issueGroups.roomConflicts.push({
          id: groupId,
          code: "ROOM_DISCIPLINE_CONFLICT",
          severity: isErrorEnabled ? "critical" : "info",
          isErrorEnabled,
          room: entry.room,
          building: entry.building,
          roomShort: entry.roomShort,
          dateIso: entry.dateIso,
          dateDisplay: entry.dateDisplay,
          time: entry.time,
          disciplines: distinctDisciplines,
          totalStudents,
          events: entry.events,
          detail
        });
        entry.events.forEach((ev) => {
          ev.hasRoomMultiDiscipline = true;
          if (isErrorEnabled) {
            ev.hasCritical = true;
            ev.hasRoomConflict = true;
            ev.issues.push({
              code: "ROOM_DISCIPLINE_CONFLICT",
              severity: "critical",
              label: "Конфликт аудитории (разные дисц.)",
              detail,
              groupId
            });
          }
        });
      } else if (entry.events.length >= 2) {
        // Merged streams of the SAME discipline: check proctor consistency
        const proctorSigs = new Set(entry.events.map((e) => e.proctors.map(normKey).sort().join("|")));
        if (proctorSigs.size >= 2) {
          mismatchIdx++;
          const groupId = `WM-${mismatchIdx}`;
          const proctorDesc = Array.from(
            new Set(entry.events.map((e) => (e.proctorRaw ? e.proctorRaw : "«Не назначен»")))
          ).join(" vs ");
          const detail = `Объединенные потоки в «${entry.room}» (${distinctDisciplines[0]}) имеют несогласованных прокторов: ${proctorDesc}`;
          issueGroups.roomProctorMismatches.push({
            id: groupId,
            code: "ROOM_PROCTOR_MISMATCH",
            severity: "warning",
            room: entry.room,
            dateIso: entry.dateIso,
            dateDisplay: entry.dateDisplay,
            time: entry.time,
            discipline: distinctDisciplines[0],
            totalStudents,
            events: entry.events,
            detail
          });
          entry.events.forEach((ev) => {
            ev.hasWarning = true;
            ev.issues.push({
              code: "ROOM_PROCTOR_MISMATCH",
              severity: "warning",
              label: "Несогласованный проктор при совмещении",
              detail,
              groupId
            });
          });
        }
      }
    });

    // 4. Per-event checks: Missing proctor & Format validation
    let formatEmptyCount = 0;
    let formatInvalidCount = 0;
    let formatValidCount = 0;

    events.forEach((ev) => {
      if (ev.proctors.length === 0) {
        if (ev.isOnline && !opts.includeOnlineProctor) {
          ev.hasOnlineNoProctor = true;
          issueGroups.onlineNoProctor.push(ev);
        } else {
          ev.hasMissingProctor = true;
          issueGroups.missingProctor.push(ev);
          ev.issues.push({
            code: "MISSING_PROCTOR",
            severity: "error",
            label: ev.isOnline ? "Без проктора (Онлайн)" : "Не назначен проктор",
            detail: `Для потока ${ev.stream || "—"} (${ev.discipline}, ${ev.room || "—"}) не указан проктор.`
          });
        }
      }

      if (ev.formatStatus === "valid") {
        formatValidCount++;
      } else {
        ev.hasFormatError = true;
        issueGroups.formatErrors.push(ev);
        if (ev.formatStatus === "empty") {
          formatEmptyCount++;
          ev.issues.push({
            code: "INVALID_FORMAT",
            severity: "error",
            label: "Не указана форма экзамена",
            detail: "Поле «Форма проведения экзамена» пустое (должно быть «Письменный» или «Тестирование»)."
          });
        } else {
          formatInvalidCount++;
          ev.issues.push({
            code: "INVALID_FORMAT",
            severity: "error",
            label: `Нестандартная форма: ${ev.formatRaw}`,
            detail: `Значение «${ev.formatRaw}» не входит в допустимый перечень («Письменный» или «Тестирование»).`
          });
        }
      }

      // Compute final severity
      if (ev.hasCritical) ev.severity = "critical";
      else if (ev.hasMissingProctor || ev.hasFormatError) ev.severity = "error";
      else if (ev.hasWarning) ev.severity = "warning";
      else ev.severity = "ok";

      ev.hasAnyProblem = ev.severity !== "ok";
    });

    // 5. Build Facets & Staff / Room Analytics
    const facetsSets = {
      departments: new Set(),
      disciplines: new Set(),
      examiners: new Set(),
      proctors: new Set(),
      programs: new Set(),
      courses: new Set(),
      languages: new Set(),
      buildings: new Set(),
      rooms: new Set(),
      dates: new Set(),
      months: new Map(),
      times: new Set(),
      formats: new Set()
    };

    const proctorMap = new Map();
    const examinerMap = new Map();
    const roomMap = new Map();

    events.forEach((ev) => {
      if (ev.department) facetsSets.departments.add(ev.department);
      if (ev.discipline) facetsSets.disciplines.add(ev.discipline);
      if (ev.examiner) facetsSets.examiners.add(ev.examiner);
      ev.proctors.forEach((p) => facetsSets.proctors.add(p));
      ev.programs.forEach((p) => facetsSets.programs.add(p));
      ev.courses.forEach((c) => facetsSets.courses.add(c));
      if (ev.language) facetsSets.languages.add(ev.language);
      if (ev.building) facetsSets.buildings.add(ev.building);
      if (ev.room) facetsSets.rooms.add(ev.room);
      if (ev.dateIso) facetsSets.dates.add(ev.dateIso);
      if (ev.monthKey) {
        if (!facetsSets.months.has(ev.monthKey)) {
          facetsSets.months.set(ev.monthKey, {
            key: ev.monthKey,
            year: ev.dateObj.year,
            month: ev.dateObj.month,
            label: `${MONTH_NAMES_RU[ev.dateObj.month - 1]} ${ev.dateObj.year}`,
            shortLabel: `${MONTH_SHORT_RU[ev.dateObj.month - 1]} ${ev.dateObj.year}`,
            count: 0,
            students: 0
          });
        }
        const mObj = facetsSets.months.get(ev.monthKey);
        mObj.count++;
        mObj.students += ev.students;
      }
      if (ev.time && ev.time !== "—") facetsSets.times.add(ev.time);
      facetsSets.formats.add(ev.formatCanonical);

      // Proctor stats
      ev.proctors.forEach((p) => {
        if (!proctorMap.has(p)) {
          proctorMap.set(p, {
            name: p,
            slots: new Set(),
            days: new Set(),
            rooms: new Set(),
            eventsCount: 0,
            studentsTotal: 0,
            proctorConflictSlots: new Set(),
            selfProctoringEvents: 0
          });
        }
        const st = proctorMap.get(p);
        st.slots.add(ev.slotKey);
        if (ev.dateIso) st.days.add(ev.dateIso);
        if (ev.room) st.rooms.add(ev.roomShort || ev.room);
        st.eventsCount++;
        st.studentsTotal += ev.students;
      });

      // Examiner stats
      if (ev.examiner) {
        if (!examinerMap.has(ev.examiner)) {
          examinerMap.set(ev.examiner, {
            name: ev.examiner,
            slots: new Set(),
            days: new Set(),
            disciplines: new Set(),
            eventsCount: 0,
            studentsTotal: 0,
            missingProctorEvents: 0,
            selfProctoringEvents: 0
          });
        }
        const st = examinerMap.get(ev.examiner);
        st.slots.add(ev.slotKey);
        if (ev.dateIso) st.days.add(ev.dateIso);
        if (ev.discipline) st.disciplines.add(ev.discipline);
        st.eventsCount++;
        st.studentsTotal += ev.students;
        if (ev.hasMissingProctor) st.missingProctorEvents++;
      }

      // Room stats
      const rKey = ev.room || "Не указана";
      if (!roomMap.has(rKey)) {
        roomMap.set(rKey, {
          room: rKey,
          building: ev.building,
          roomShort: ev.roomShort,
          isOnline: ev.isOnline,
          slotsMap: new Map(),
          days: new Set(),
          eventsCount: 0,
          studentsTotal: 0,
          conflictSlots: new Set()
        });
      }
      const rSt = roomMap.get(rKey);
      if (ev.dateIso) rSt.days.add(ev.dateIso);
      rSt.eventsCount++;
      rSt.studentsTotal += ev.students;
      if (!rSt.slotsMap.has(ev.slotKey)) rSt.slotsMap.set(ev.slotKey, 0);
      rSt.slotsMap.set(ev.slotKey, rSt.slotsMap.get(ev.slotKey) + ev.students);
      if (ev.hasRoomConflict) rSt.conflictSlots.add(ev.slotKey);
    });

    // Attach conflict counts to proctor & examiner stats
    issueGroups.proctorConflicts.forEach((c) => {
      if (proctorMap.has(c.person)) {
        proctorMap.get(c.person).proctorConflictSlots.add(`${c.dateIso}|${c.time}`);
      }
    });
    issueGroups.selfProctoring.forEach((c) => {
      if (proctorMap.has(c.person)) {
        proctorMap.get(c.person).selfProctoringEvents++;
      }
      if (examinerMap.has(c.person)) {
        examinerMap.get(c.person).selfProctoringEvents++;
      }
    });

    const sortRu = (a, b) => a.localeCompare(b, "ru");

    const proctorStats = Array.from(proctorMap.values())
      .map((s) => ({
        name: s.name,
        slotsCount: s.slots.size,
        daysCount: s.days.size,
        days: Array.from(s.days).sort(),
        roomsCount: s.rooms.size,
        rooms: Array.from(s.rooms).sort(sortRu),
        eventsCount: s.eventsCount,
        studentsTotal: s.studentsTotal,
        proctorConflicts: s.proctorConflictSlots.size,
        selfProctoringCount: s.selfProctoringEvents,
        totalConflicts: s.proctorConflictSlots.size + s.selfProctoringEvents
      }))
      .sort((a, b) => b.totalConflicts - a.totalConflicts || b.slotsCount - a.slotsCount || b.studentsTotal - a.studentsTotal);

    const examinerStats = Array.from(examinerMap.values())
      .map((s) => ({
        name: s.name,
        slotsCount: s.slots.size,
        daysCount: s.days.size,
        days: Array.from(s.days).sort(),
        disciplines: Array.from(s.disciplines).sort(sortRu),
        eventsCount: s.eventsCount,
        studentsTotal: s.studentsTotal,
        missingProctorEvents: s.missingProctorEvents,
        selfProctoringCount: s.selfProctoringEvents
      }))
      .sort((a, b) => b.selfProctoringCount - a.selfProctoringCount || b.eventsCount - a.eventsCount || b.studentsTotal - a.studentsTotal);

    const dualRoleStats = [];
    proctorMap.forEach((pSt, name) => {
      if (examinerMap.has(name)) {
        const eSt = examinerMap.get(name);
        dualRoleStats.push({
          name,
          asExaminerSlots: eSt.slots.size,
          asExaminerEvents: eSt.eventsCount,
          asProctorSlots: pSt.slots.size,
          asProctorEvents: pSt.eventsCount,
          selfProctoringCount: pSt.selfProctoringEvents,
          totalSlots: new Set([...eSt.slots, ...pSt.slots]).size
        });
      }
    });
    dualRoleStats.sort((a, b) => b.selfProctoringCount - a.selfProctoringCount || b.totalSlots - a.totalSlots);

    const roomStats = Array.from(roomMap.values())
      .map((r) => {
        let maxSlotStudents = 0;
        r.slotsMap.forEach((v) => {
          if (v > maxSlotStudents) maxSlotStudents = v;
        });
        return {
          room: r.room,
          building: r.building,
          roomShort: r.roomShort,
          isOnline: r.isOnline,
          slotsCount: r.slotsMap.size,
          daysCount: r.days.size,
          eventsCount: r.eventsCount,
          studentsTotal: r.studentsTotal,
          maxSlotStudents,
          conflictSlotsCount: r.conflictSlots.size
        };
      })
      .sort((a, b) => b.conflictSlotsCount - a.conflictSlotsCount || b.slotsCount - a.slotsCount || b.studentsTotal - a.studentsTotal);

    const totalEvents = events.length;
    const totalStudents = events.reduce((sum, e) => sum + e.students, 0);
    const offlineEventsCount = events.filter((e) => !e.isOnline).length;
    const offlineWithProctor = events.filter((e) => !e.isOnline && e.proctors.length > 0).length;
    const denominatorForProctor = opts.includeOnlineProctor ? totalEvents : offlineEventsCount;
    const numeratorForProctor = opts.includeOnlineProctor
      ? events.filter((e) => e.proctors.length > 0).length
      : offlineWithProctor;

    const roomActiveConflictsCount = opts.checkRoomDisciplineConflict ? issueGroups.roomConflicts.length : 0;

    const kpis = {
      totalEvents,
      totalStudents,
      criticalGroupsCount:
        issueGroups.proctorConflicts.length +
        issueGroups.selfProctoring.length +
        roomActiveConflictsCount,
      criticalEventsCount: events.filter((e) => e.hasCritical).length,
      proctorConflictCount: issueGroups.proctorConflicts.length,
      selfProctoringCount: issueGroups.selfProctoring.length,
      roomConflictCount: roomActiveConflictsCount,
      roomMultiDisciplineCount: issueGroups.roomConflicts.length,
      missingProctorCount: issueGroups.missingProctor.length,
      onlineMissingProctorCount: issueGroups.onlineNoProctor.length,
      formatErrorCount: issueGroups.formatErrors.length,
      formatEmptyCount,
      formatInvalidCount,
      formatValidCount,
      warningGroupsCount: issueGroups.roomProctorMismatches.length,
      warningEventsCount: events.filter((e) => e.hasWarning).length,
      cleanEventsCount: events.filter((e) => !e.hasAnyProblem).length,
      proctorCoveragePct:
        denominatorForProctor > 0 ? Math.round((numeratorForProctor / denominatorForProctor) * 1000) / 10 : 100,
      formatCoveragePct:
        totalEvents > 0 ? Math.round((formatValidCount / totalEvents) * 1000) / 10 : 100,
      uniqueRooms: facetsSets.rooms.size,
      uniqueProctors: facetsSets.proctors.size,
      uniqueExaminers: facetsSets.examiners.size,
      uniqueDisciplines: facetsSets.disciplines.size,
      uniqueDays: facetsSets.dates.size
    };

    const facets = {
      departments: Array.from(facetsSets.departments).sort(sortRu),
      disciplines: Array.from(facetsSets.disciplines).sort(sortRu),
      examiners: Array.from(facetsSets.examiners).sort(sortRu),
      proctors: Array.from(facetsSets.proctors).sort(sortRu),
      programs: Array.from(facetsSets.programs).sort(sortRu),
      courses: Array.from(facetsSets.courses).sort((a, b) => (parseInt(a, 10) || 99) - (parseInt(b, 10) || 99)),
      languages: Array.from(facetsSets.languages).sort(sortRu),
      buildings: Array.from(facetsSets.buildings).sort(sortRu),
      rooms: Array.from(facetsSets.rooms).sort(sortRu),
      dates: Array.from(facetsSets.dates).sort(),
      months: Array.from(facetsSets.months.values()).sort((a, b) => a.key.localeCompare(b.key)),
      times: Array.from(facetsSets.times).sort(),
      formats: Array.from(facetsSets.formats).sort(sortRu)
    };

    return {
      options: opts,
      events,
      kpis,
      issueGroups,
      facets,
      proctorStats,
      examinerStats,
      dualRoleStats,
      roomStats
    };
  }

  function filterEvents(events, filters) {
    if (!filters) return events;
    const q = normKey(filters.search || "");
    const dateFrom = filters.dateFrom || "";
    const dateTo = filters.dateTo || "";
    const dept = filters.department || "";
    const disc = filters.discipline || "";
    const exam = filters.examiner || "";
    const proc = filters.proctor || "";
    const prog = filters.program || "";
    const course = filters.course || "";
    const lang = filters.language || "";
    const bldgs = Array.isArray(filters.buildings)
      ? filters.buildings.filter(Boolean)
      : filters.building
        ? [filters.building]
        : [];
    const rms = Array.isArray(filters.rooms)
      ? filters.rooms.filter(Boolean)
      : filters.room
        ? [filters.room]
        : [];
    const fmt = filters.format || "";
    const status = filters.status || "";

    return events.filter((ev) => {
      if (q && !ev.searchBlob.includes(q)) return false;
      if (dateFrom && (!ev.dateIso || ev.dateIso < dateFrom)) return false;
      if (dateTo && (!ev.dateIso || ev.dateIso > dateTo)) return false;
      if (dept && ev.department !== dept) return false;
      if (disc && ev.discipline !== disc) return false;
      if (exam && ev.examiner !== exam) return false;
      if (proc) {
        if (proc === "__NONE__") {
          if (ev.proctors.length > 0) return false;
        } else if (!ev.proctors.includes(proc)) {
          return false;
        }
      }
      if (prog && !ev.programs.includes(prog)) return false;
      if (course && !ev.courses.includes(course)) return false;
      if (lang && ev.language !== lang) return false;
      if (bldgs.length && !bldgs.includes(ev.building)) return false;
      if (rms.length && !rms.includes(ev.room)) return false;

      if (fmt) {
        if (fmt === "__EMPTY__" && ev.formatStatus !== "empty") return false;
        if (fmt === "__INVALID__" && ev.formatStatus !== "invalid") return false;
        if (fmt === "__VALID__" && ev.formatStatus !== "valid") return false;
        if (fmt !== "__EMPTY__" && fmt !== "__INVALID__" && fmt !== "__VALID__" && ev.formatCanonical !== fmt) return false;
      }

      if (status) {
        if (status === "any_problem" && !ev.hasAnyProblem) return false;
        if (status === "critical" && !ev.hasCritical) return false;
        if (status === "proctor_conflict" && !ev.hasProctorConflict) return false;
        if (status === "self_proctoring" && !ev.hasSelfProctoring) return false;
        if (status === "room_conflict" && !ev.hasRoomMultiDiscipline) return false;
        if (status === "missing_proctor" && !ev.hasMissingProctor) return false;
        if (status === "online_no_proctor" && !ev.hasOnlineNoProctor) return false;
        if (status === "format_error" && !ev.hasFormatError) return false;
        if (status === "warning" && !ev.hasWarning) return false;
        if (status === "ok" && ev.hasAnyProblem) return false;
      }

      return true;
    });
  }

  function autoFitColumns(ws, aoa) {
    const colWidths = [];
    aoa.forEach((row) => {
      row.forEach((cell, idx) => {
        const len = String(cell === null || cell === undefined ? "" : cell).length;
        colWidths[idx] = Math.min(55, Math.max(colWidths[idx] || 10, len + 3));
      });
    });
    ws["!cols"] = colWidths.map((wch) => ({ wch }));
  }

  function appendSheet(wb, name, aoa, XLSX) {
    const safeName = name.slice(0, 31).replace(/[\\/?*[\]:]/g, " ");
    const ws = XLSX.utils.aoa_to_sheet(aoa);
    autoFitColumns(ws, aoa);
    XLSX.utils.book_append_sheet(wb, ws, safeName);
  }

  function buildErrorReportWorkbook(analysis, meta, XLSX) {
    const wb = XLSX.utils.book_new();
    const k = analysis.kpis;
    const g = analysis.issueGroups;

    // 1. Summary sheet
    const summaryAoa = [
      ["Отчет о контроле расписания экзаменов АУНГ", ""],
      ["Источник данных", (meta && meta.sourceName) || "Выгрузка"],
      ["Дата выгрузки из файла", (meta && meta.exportDateDisplay) || "Не указана"],
      ["Период анализа", (meta && meta.periodLabel) || "Все месяцы"],
      ["Заголовок документа", (meta && meta.title) || ""],
      ["Дата формирования отчета", new Date().toLocaleString("ru-RU")],
      ["Учитывать «Онлайн» в ошибках прокторов", analysis.options.includeOnlineProctor ? "Да" : "Нет"],
      ["Считать ошибкой разные дисциплины в 1 аудитории", analysis.options.checkRoomDisciplineConflict ? "Да" : "Нет (статистика)"],
      ["", ""],
      ["Показатель", "Значение"],
      ["Всего экзаменационных событий", k.totalEvents],
      ["Всего студенто-экзаменов", k.totalStudents],
      ["Критических конфликтов (групп)", k.criticalGroupsCount],
      ["  — Проктор в 2+ аудиториях одновременно", k.proctorConflictCount],
      ["  — Самопрокторинг (экзаменатор = проктор на своем экзамене)", k.selfProctoringCount],
      ["  — Разные дисциплины в одной аудитории (вкл. в ошибки)", k.roomConflictCount],
      ["Разные дисциплины в одной аудитории (всего случаев, статистика)", k.roomMultiDisciplineCount],
      ["Событий без проктора (ошибка)", k.missingProctorCount],
      ["Онлайн-событий без проктора (инфо)", k.onlineMissingProctorCount],
      ["Событий с ошибкой формы проведения", k.formatErrorCount],
      ["  — Пустая форма проведения", k.formatEmptyCount],
      ["  — Нестандартная форма проведения", k.formatInvalidCount],
      ["Предупреждений (несогласованный проктор при совмещении)", k.warningGroupsCount],
      ["Покрытие прокторами (%)", `${k.proctorCoveragePct}%`],
      ["Корректная форма проведения (%)", `${k.formatCoveragePct}%`]
    ];
    appendSheet(wb, "Сводка", summaryAoa, XLSX);

    // 2. Proctor conflicts
    const pcAoa = [
      ["Код", "Дата", "Время", "Проктор", "Аудитории", "Поток", "Дисциплина", "Экзаменатор", "Кол-во студ."]
    ];
    g.proctorConflicts.forEach((c) => {
      c.events.forEach((ev) => {
        pcAoa.push([c.id, ev.dateDisplay, ev.time, c.person, ev.room, ev.stream, ev.discipline, ev.examiner, ev.students]);
      });
    });
    if (pcAoa.length === 1) pcAoa.push(["Конфликтов не обнаружено"]);
    appendSheet(wb, "Конфликты прокторов", pcAoa, XLSX);

    // 3. Self-proctoring
    const spAoa = [
      ["Код", "Дата", "Время", "Сотрудник (Экзаменатор и Проктор)", "Поток", "Дисциплина", "Аудитория", "Кол-во студ."]
    ];
    g.selfProctoring.forEach((c) => {
      const ev = c.event;
      spAoa.push([c.id, ev.dateDisplay, ev.time, c.person, ev.stream, ev.discipline, ev.room, ev.students]);
    });
    if (spAoa.length === 1) spAoa.push(["Случаев самопрокторинга не обнаружено"]);
    appendSheet(wb, "Самопрокторинг", spAoa, XLSX);

    // 4. Room discipline conflicts
    const rmAoa = [
      ["Код", "Дата", "Время", "Аудитория", "Суммарно студ.", "Поток", "Дисциплина", "Экзаменатор", "Проктор", "Студ. в потоке"]
    ];
    g.roomConflicts.forEach((c) => {
      c.events.forEach((ev) => {
        rmAoa.push([c.id, ev.dateDisplay, ev.time, ev.room, c.totalStudents, ev.stream, ev.discipline, ev.examiner, ev.proctorRaw || "—", ev.students]);
      });
    });
    if (rmAoa.length === 1) rmAoa.push(["Конфликтов аудиторий не обнаружено"]);
    appendSheet(wb, "Конфликты аудиторий", rmAoa, XLSX);

    // 5. Missing proctors
    const mpAoa = [
      ["Дата", "Время", "Аудитория", "Поток", "Дисциплина", "Отдел", "Экзаменатор", "Языковое отделение", "Кол-во студ."]
    ];
    g.missingProctor.forEach((ev) => {
      mpAoa.push([ev.dateDisplay, ev.time, ev.room, ev.stream, ev.discipline, ev.department, ev.examiner, ev.language, ev.students]);
    });
    if (mpAoa.length === 1) mpAoa.push(["Событий без проктора не обнаружено"]);
    appendSheet(wb, "Без проктора", mpAoa, XLSX);

    // 6. Format errors
    const fmAoa = [
      ["Дата", "Время", "Поток", "Дисциплина", "Отдел", "Экзаменатор", "Проктор", "Текущее значение формы", "Аудитория", "Кол-во студ."]
    ];
    g.formatErrors.forEach((ev) => {
      fmAoa.push([
        ev.dateDisplay,
        ev.time,
        ev.stream,
        ev.discipline,
        ev.department,
        ev.examiner,
        ev.proctorRaw || "—",
        ev.formatRaw || "(пусто)",
        ev.room,
        ev.students
      ]);
    });
    if (fmAoa.length === 1) fmAoa.push(["Ошибок формы проведения не обнаружено"]);
    appendSheet(wb, "Ошибка формы экзамена", fmAoa, XLSX);

    // 7. Warnings (merged stream proctor mismatch)
    const wmAoa = [
      ["Код", "Дата", "Время", "Аудитория", "Дисциплина", "Поток", "Проктор", "Кол-во студ.", "Описание"]
    ];
    g.roomProctorMismatches.forEach((c) => {
      c.events.forEach((ev) => {
        wmAoa.push([c.id, ev.dateDisplay, ev.time, ev.room, ev.discipline, ev.stream, ev.proctorRaw || "(не назначен)", ev.students, c.detail]);
      });
    });
    if (wmAoa.length === 1) wmAoa.push(["Предупреждений не обнаружено"]);
    appendSheet(wb, "Предупреждения", wmAoa, XLSX);

    return wb;
  }

  function buildFilteredTableWorkbook(filteredEvents, meta, XLSX) {
    const wb = XLSX.utils.book_new();
    const aoa = [
      [
        "Дата",
        "Время",
        "Аудитория",
        "Суммарно в ауд.",
        "Поток/группа",
        "Дисциплина",
        "Отдел дисциплины",
        "Экзаменатор",
        "Проктор",
        "Форма проведения",
        "Языковое отделение",
        "Курс",
        "Образовательная программа",
        "Кол-во обучающихся",
        "Статус контроля",
        "Выявленные проблемы"
      ]
    ];

    const severityLabel = {
      critical: "Критический конфликт",
      error: "Ошибка заполнения",
      warning: "Предупреждение",
      ok: "Норма"
    };

    filteredEvents.forEach((ev) => {
      aoa.push([
        ev.dateDisplay,
        ev.time,
        ev.room,
        ev.isOnline ? ev.students : ev.roomSlotTotalStudents,
        ev.stream,
        ev.discipline,
        ev.department,
        ev.examiner,
        ev.proctorRaw || "",
        ev.formatRaw || "",
        ev.language,
        ev.courseRaw,
        ev.programRaw,
        ev.students,
        severityLabel[ev.severity] || ev.severity,
        ev.issues.map((i) => i.label).join("; ")
      ]);
    });

    appendSheet(wb, "Реестр экзаменов", aoa, XLSX);
    return wb;
  }

  function buildPrintableSchedule(events, options) {
    const opts = Object.assign({ collapseStreams: true, groupByBuildingFirst: false }, options || {});
    const list = Array.isArray(events) ? events : [];

    const sortBuildings = (a, b) => {
      if (a === "Онлайн" && b !== "Онлайн") return 1;
      if (b === "Онлайн" && a !== "Онлайн") return -1;
      return a.localeCompare(b, "ru");
    };
    const sortRoomShort = (a, b) => a.localeCompare(b, "ru", { numeric: true });

    const groupRoomItems = (roomEvents) => {
      if (!opts.collapseStreams) {
        return [...roomEvents]
          .sort((a, b) => a.discipline.localeCompare(b.discipline, "ru") || (a.stream || "").localeCompare(b.stream || "", "ru", { numeric: true }))
          .map((ev) => ({
            discipline: ev.discipline,
            department: ev.department,
            examiner: ev.examiner,
            proctorRaw: ev.proctorRaw,
            formatCanonical: ev.formatCanonical,
            formatStatus: ev.formatStatus,
            students: ev.students,
            streamCount: 1,
            streams: ev.stream ? [ev.stream] : [],
            languages: ev.language ? [ev.language] : [],
            courses: [...ev.courses],
            programs: [...ev.programs],
            eventIds: [ev.id]
          }));
      }

      const itemMap = new Map();
      roomEvents.forEach((ev) => {
        const key = `${normKey(ev.discipline)}|${normKey(ev.examiner)}|${normKey(ev.proctorRaw)}|${normKey(ev.formatCanonical)}`;
        if (!itemMap.has(key)) {
          itemMap.set(key, {
            discipline: ev.discipline,
            department: ev.department,
            examiner: ev.examiner,
            proctorRaw: ev.proctorRaw,
            formatCanonical: ev.formatCanonical,
            formatStatus: ev.formatStatus,
            students: 0,
            streamCount: 0,
            streams: [],
            languagesSet: new Set(),
            coursesSet: new Set(),
            programsSet: new Set(),
            eventIds: []
          });
        }
        const item = itemMap.get(key);
        item.students += ev.students || 0;
        item.streamCount++;
        if (ev.stream) item.streams.push(ev.stream);
        if (ev.language) item.languagesSet.add(ev.language);
        ev.courses.forEach((c) => item.coursesSet.add(c));
        ev.programs.forEach((p) => item.programsSet.add(p));
        item.eventIds.push(ev.id);
      });

      return Array.from(itemMap.values())
        .map((it) => ({
          discipline: it.discipline,
          department: it.department,
          examiner: it.examiner,
          proctorRaw: it.proctorRaw,
          formatCanonical: it.formatCanonical,
          formatStatus: it.formatStatus,
          students: it.students,
          streamCount: it.streamCount,
          streams: it.streams,
          languages: Array.from(it.languagesSet).sort((a, b) => a.localeCompare(b, "ru")),
          courses: Array.from(it.coursesSet).sort((a, b) => (parseInt(a, 10) || 99) - (parseInt(b, 10) || 99)),
          programs: Array.from(it.programsSet).sort((a, b) => a.localeCompare(b, "ru")),
          eventIds: it.eventIds
        }))
        .sort((a, b) => a.discipline.localeCompare(b.discipline, "ru") || (a.examiner || "").localeCompare(b.examiner || "", "ru"));
    };

    const buildDaysHierarchy = (srcEvents) => {
      const dayMap = new Map();
      srcEvents.forEach((ev) => {
        const dKey = ev.dateIso || "no-date";
        if (!dayMap.has(dKey)) {
          dayMap.set(dKey, {
            dateIso: ev.dateIso || "",
            dateDisplay: ev.dateDisplay || "Без даты",
            dateHuman: ev.dateIso ? formatDateHuman(ev.dateIso) : "Без даты",
            events: []
          });
        }
        dayMap.get(dKey).events.push(ev);
      });

      const sortedKeys = Array.from(dayMap.keys()).sort((a, b) => {
        if (a === "no-date") return 1;
        if (b === "no-date") return -1;
        return a.localeCompare(b);
      });

      return sortedKeys.map((dKey) => {
        const dEntry = dayMap.get(dKey);
        const slotMap = new Map();
        dEntry.events.forEach((ev) => {
          const tKey = ev.time || "—";
          if (!slotMap.has(tKey)) slotMap.set(tKey, []);
          slotMap.get(tKey).push(ev);
        });

        const uniqueRoomsSet = new Set();
        let dayRowCount = 0;

        const slots = Array.from(slotMap.keys())
          .sort()
          .map((tKey) => {
            const slotEvents = slotMap.get(tKey);
            const bldgMap = new Map();
            slotEvents.forEach((ev) => {
              const bKey = ev.building || "Не указана";
              if (!bldgMap.has(bKey)) bldgMap.set(bKey, []);
              bldgMap.get(bKey).push(ev);
            });

            let slotRowCount = 0;
            const buildings = Array.from(bldgMap.keys())
              .sort(sortBuildings)
              .map((bKey) => {
                const bEvents = bldgMap.get(bKey);
                const roomMap = new Map();
                bEvents.forEach((ev) => {
                  const rKey = ev.room || "Не указана";
                  uniqueRoomsSet.add(rKey);
                  if (!roomMap.has(rKey)) {
                    roomMap.set(rKey, {
                      room: rKey,
                      roomShort: ev.roomShort || rKey,
                      isOnline: ev.isOnline,
                      events: []
                    });
                  }
                  roomMap.get(rKey).events.push(ev);
                });

                let bldgRowCount = 0;
                const rooms = Array.from(roomMap.values())
                  .sort((a, b) => sortRoomShort(a.roomShort, b.roomShort))
                  .map((rObj) => {
                    const items = groupRoomItems(rObj.events);
                    const roomTotalStudents = rObj.events.reduce((s, e) => s + (e.students || 0), 0);
                    bldgRowCount += items.length;
                    return {
                      room: rObj.room,
                      roomShort: rObj.roomShort,
                      isOnline: rObj.isOnline,
                      roomTotalStudents,
                      roomStreamCount: rObj.events.length,
                      rowCount: items.length,
                      items
                    };
                  });

                slotRowCount += bldgRowCount;
                return {
                  building: bKey,
                  rowCount: bldgRowCount,
                  totalStudents: bEvents.reduce((s, e) => s + (e.students || 0), 0),
                  totalStreams: bEvents.length,
                  rooms
                };
              });

            dayRowCount += slotRowCount;
            return {
              time: tKey,
              rowCount: slotRowCount,
              totalStudents: slotEvents.reduce((s, e) => s + (e.students || 0), 0),
              totalStreams: slotEvents.length,
              buildings
            };
          });

        return {
          dateIso: dEntry.dateIso,
          dateDisplay: dEntry.dateDisplay,
          dateHuman: dEntry.dateHuman,
          totalStreams: dEntry.events.length,
          totalStudents: dEntry.events.reduce((s, e) => s + (e.students || 0), 0),
          uniqueRoomsCount: uniqueRoomsSet.size,
          rowCount: dayRowCount,
          slots
        };
      });
    };

    const totalStudents = list.reduce((s, e) => s + (e.students || 0), 0);
    const allDaysSet = new Set(list.map((e) => e.dateIso).filter(Boolean));
    const allBuildingsSet = new Set(list.map((e) => e.building).filter(Boolean));

    if (!opts.groupByBuildingFirst) {
      return {
        mode: "day",
        totalEvents: list.length,
        totalStudents,
        totalDays: allDaysSet.size,
        totalBuildings: allBuildingsSet.size,
        days: buildDaysHierarchy(list),
        buildings: []
      };
    }

    const byBldg = new Map();
    list.forEach((ev) => {
      const bKey = ev.building || "Не указана";
      if (!byBldg.has(bKey)) byBldg.set(bKey, []);
      byBldg.get(bKey).push(ev);
    });

    const buildings = Array.from(byBldg.keys())
      .sort(sortBuildings)
      .map((bKey) => {
        const bEvents = byBldg.get(bKey);
        const days = buildDaysHierarchy(bEvents);
        return {
          building: bKey,
          totalStreams: bEvents.length,
          totalStudents: bEvents.reduce((s, e) => s + (e.students || 0), 0),
          daysCount: days.length,
          days
        };
      });

    return {
      mode: "building",
      totalEvents: list.length,
      totalStudents,
      totalDays: allDaysSet.size,
      totalBuildings: buildings.length,
      days: [],
      buildings
    };
  }

  function formatDateHuman(iso) {
    if (!iso) return "";
    const parts = iso.split("-");
    if (parts.length !== 3) return iso;
    const y = parseInt(parts[0], 10);
    const m = parseInt(parts[1], 10);
    const d = parseInt(parts[2], 10);
    const dt = new Date(y, m - 1, d);
    const wdNames = ["Воскресенье", "Понедельник", "Вторник", "Среда", "Четверг", "Пятница", "Суббота"];
    return `${d} ${MONTH_NAMES_GEN_RU[m - 1]} ${y} (${wdNames[dt.getDay()]})`;
  }

  return {
    ALLOWED_FORMATS,
    MONTH_NAMES_RU,
    MONTH_NAMES_GEN_RU,
    MONTH_SHORT_RU,
    cleanText,
    normKey,
    extractExportDateFromFilename,
    serializeBaselineJs,
    deserializeBaselineJs,
    parseDateValue,
    parseTimeValue,
    parsePrograms,
    parseCourses,
    parseProctors,
    parseRoom,
    parseFormat,
    parseWorkbook,
    parseBaseline,
    normalizeRows,
    extractAvailableMonths,
    analyzeSchedule,
    filterEvents,
    buildErrorReportWorkbook,
    buildFilteredTableWorkbook,
    buildPrintableSchedule,
    formatDateHuman
  };
});
