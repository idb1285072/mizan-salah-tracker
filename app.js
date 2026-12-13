(() => {
  'use strict';

  const STORAGE_KEY = 'mizan_tracker_v1';
  const IDB_NAME = 'mizan_fs_db';
  const IDB_STORE = 'handles';
  const HANDLE_KEY = 'linked_excel_handle';

  const PRAYERS = [
    { key: 'Fajr', arabic: 'الفجر' },
    { key: 'Dhuhr', arabic: 'الظهر' },
    { key: 'Asr', arabic: 'العصر' },
    { key: 'Maghrib', arabic: 'المغرب' },
    { key: 'Isha', arabic: 'العشاء' }
  ];

  const PRAYER_STATUSES = ['Jamaah', 'On Time', 'Qada', 'Missed'];

  const DEFAULT_HABITS = [
    { id: 'h_quran', name: 'Quran Reading', category: 'Spiritual', target: '4 pages' },
    { id: 'h_adhkar', name: 'Morning & Evening Adhkar', category: 'Spiritual', target: '2x daily' },
    { id: 'h_sadaqah', name: 'Sadaqah or Act of Kindness', category: 'Character', target: '1 daily' },
    { id: 'h_health', name: 'Exercise / Walk', category: 'Health', target: '20 min' },
    { id: 'h_learning', name: 'Beneficial Reading / Study', category: 'Knowledge', target: '20 min' },
    { id: 'h_speech', name: 'Guard Tongue & Lower Gaze', category: 'Character', target: 'Mindful' }
  ];

  // Application State
  let state = loadState();
  let selectedDate = getTodayISO();
  let activeExcelSheet = 'Salah_Log';
  let linkedFileHandle = null;
  let syncDebounceTimer = null;
  let toastTimer = null;

  // DOM Elements
  const el = {
    datePicker: document.getElementById('datePicker'),
    hijriDate: document.getElementById('hijriDate'),
    btnPrevDay: document.getElementById('btnPrevDay'),
    btnNextDay: document.getElementById('btnNextDay'),
    btnToday: document.getElementById('btnToday'),

    salahList: document.getElementById('salahList'),
    salahDayBadge: document.getElementById('salahDayBadge'),
    chkSunnah: document.getElementById('chkSunnah'),
    chkWitr: document.getElementById('chkWitr'),
    chkTahajjud: document.getElementById('chkTahajjud'),
    chkDuha: document.getElementById('chkDuha'),
    salahNotes: document.getElementById('salahNotes'),

    habitList: document.getElementById('habitList'),
    btnOpenAddHabit: document.getElementById('btnOpenAddHabit'),
    addHabitForm: document.getElementById('addHabitForm'),
    btnCancelAddHabit: document.getElementById('btnCancelAddHabit'),
    newHabitName: document.getElementById('newHabitName'),
    newHabitCategory: document.getElementById('newHabitCategory'),
    newHabitTarget: document.getElementById('newHabitTarget'),

    moodSelector: document.getElementById('moodSelector'),
    journalGratitude: document.getElementById('journalGratitude'),
    journalReflection: document.getElementById('journalReflection'),
    journalDua: document.getElementById('journalDua'),

    todaySalahScore: document.getElementById('todaySalahScore'),
    todayHabitsScore: document.getElementById('todayHabitsScore'),
    currentStreakVal: document.getElementById('currentStreakVal'),
    lastSyncVal: document.getElementById('lastSyncVal'),

    excelStatusDot: document.getElementById('excelStatusDot'),
    excelStatusText: document.getElementById('excelStatusText'),
    btnLinkExcel: document.getElementById('btnLinkExcel'),
    btnReconnectExcel: document.getElementById('btnReconnectExcel'),
    btnExportExcel: document.getElementById('btnExportExcel'),
    inputImportExcel: document.getElementById('inputImportExcel'),
    chkAutoDownload: document.getElementById('chkAutoDownload'),
    syncBanner: document.getElementById('syncBanner'),
    btnDismissBanner: document.getElementById('btnDismissBanner'),
    fsApiFallbackNote: document.getElementById('fsApiFallbackNote'),

    btnThemeToggle: document.getElementById('btnThemeToggle'),
    iconSun: document.getElementById('iconSun'),
    iconMoon: document.getElementById('iconMoon'),

    kpiTotalDays: document.getElementById('kpiTotalDays'),
    kpiOnTimeRate: document.getElementById('kpiOnTimeRate'),
    kpiJamaahRate: document.getElementById('kpiJamaahRate'),
    kpiBestStreak: document.getElementById('kpiBestStreak'),
    salahHeatmap: document.getElementById('salahHeatmap'),
    habitAnalyticsList: document.getElementById('habitAnalyticsList'),

    sheetTabs: document.getElementById('sheetTabs'),
    excelPreviewTable: document.getElementById('excelPreviewTable'),
    btnBackupJson: document.getElementById('btnBackupJson'),
    inputRestoreJson: document.getElementById('inputRestoreJson'),
    btnResetData: document.getElementById('btnResetData'),
    toast: document.getElementById('toast')
  };

  // --- Initialization ---
  async function init() {
    registerServiceWorker();
    applyTheme(state.settings.theme || 'light');
    el.chkAutoDownload.checked = Boolean(state.settings.autoDownload);
    if (state.settings.bannerDismissed) {
      el.syncBanner.classList.add('hidden');
    }

    if (!supportsFileSystemAccess()) {
      el.fsApiFallbackNote.classList.remove('hidden');
      el.btnLinkExcel.textContent = 'Export .xlsx';
      el.btnLinkExcel.title = 'Direct file linking requires Chrome/Edge on localhost or HTTPS. Click to export .xlsx.';
    } else {
      await checkSavedFileHandle();
    }

    el.datePicker.value = selectedDate;
    bindEvents();
    renderAll();
  }

  function loadState() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        return {
          habits: Array.isArray(parsed.habits) && parsed.habits.length ? parsed.habits : [...DEFAULT_HABITS],
          days: parsed.days || {},
          settings: parsed.settings || { theme: 'light', autoDownload: false, bannerDismissed: false },
          lastSyncedAt: parsed.lastSyncedAt || null
        };
      }
    } catch (e) {
      console.warn('Could not load saved state:', e);
    }
    return {
      habits: [...DEFAULT_HABITS],
      days: {},
      settings: { theme: 'light', autoDownload: false, bannerDismissed: false },
      lastSyncedAt: null
    };
  }

  function saveStateLocal() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    } catch (e) {
      console.error('Failed to save to localStorage:', e);
    }
  }

  function getDayRecord(dateStr) {
    if (!state.days[dateStr]) {
      state.days[dateStr] = {
        salah: {
          Fajr: 'Not Logged',
          Dhuhr: 'Not Logged',
          Asr: 'Not Logged',
          Maghrib: 'Not Logged',
          Isha: 'Not Logged',
          sunnah: false,
          witr: false,
          tahajjud: false,
          duha: false,
          notes: ''
        },
        habits: {},
        journal: {
          mood: '',
          gratitude: '',
          reflection: '',
          dua: ''
        }
      };
    }
    return state.days[dateStr];
  }

  function getTodayISO() {
    const now = new Date();
    const y = now.getFullYear();
    const m = String(now.getMonth() + 1).padStart(2, '0');
    const d = String(now.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }

  function shiftDate(dateStr, deltaDays) {
    const [y, m, d] = dateStr.split('-').map(Number);
    const dt = new Date(y, m - 1, d + deltaDays);
    const ny = dt.getFullYear();
    const nm = String(dt.getMonth() + 1).padStart(2, '0');
    const nd = String(dt.getDate()).padStart(2, '0');
    return `${ny}-${nm}-${nd}`;
  }

  function formatHijri(dateStr) {
    try {
      const [y, m, d] = dateStr.split('-').map(Number);
      const dt = new Date(y, m - 1, d);
      return new Intl.DateTimeFormat('en-TN-u-ca-islamic-umalqura', {
        day: 'numeric',
        month: 'long',
        year: 'numeric'
      }).format(dt);
    } catch {
      return '';
    }
  }

  // --- Event Bindings ---
  function bindEvents() {
    // Tabs
    document.querySelectorAll('.tab').forEach(btn => {
      btn.addEventListener('click', () => {
        document.querySelectorAll('.tab').forEach(t => {
          t.classList.remove('active');
          t.setAttribute('aria-selected', 'false');
        });
        document.querySelectorAll('.tab-panel').forEach(p => p.classList.remove('active'));
        btn.classList.add('active');
        btn.setAttribute('aria-selected', 'true');
        const target = btn.dataset.tab;
        document.getElementById(`panel-${target}`).classList.add('active');

        if (target === 'analytics') renderAnalytics();
        if (target === 'excel') renderExcelPreview();
      });
    });

    // Date navigation
    el.datePicker.addEventListener('change', (e) => {
      if (e.target.value) {
        selectedDate = e.target.value;
        renderAll();
      }
    });
    el.btnPrevDay.addEventListener('click', () => {
      selectedDate = shiftDate(selectedDate, -1);
      el.datePicker.value = selectedDate;
      renderAll();
    });
    el.btnNextDay.addEventListener('click', () => {
      selectedDate = shiftDate(selectedDate, 1);
      el.datePicker.value = selectedDate;
      renderAll();
    });
    el.btnToday.addEventListener('click', () => {
      selectedDate = getTodayISO();
      el.datePicker.value = selectedDate;
      renderAll();
    });

    // Nafl & Salah Notes
    const bindNafl = (checkbox, key) => {
      checkbox.addEventListener('change', () => {
        const day = getDayRecord(selectedDate);
        day.salah[key] = checkbox.checked;
        commitEntry();
      });
    };
    bindNafl(el.chkSunnah, 'sunnah');
    bindNafl(el.chkWitr, 'witr');
    bindNafl(el.chkTahajjud, 'tahajjud');
    bindNafl(el.chkDuha, 'duha');

    el.salahNotes.addEventListener('input', () => {
      const day = getDayRecord(selectedDate);
      day.salah.notes = el.salahNotes.value;
      commitEntryDebounced();
    });

    // Add Habit
    el.btnOpenAddHabit.addEventListener('click', () => {
      el.addHabitForm.classList.toggle('hidden');
      if (!el.addHabitForm.classList.contains('hidden')) {
        el.newHabitName.focus();
      }
    });
    el.btnCancelAddHabit.addEventListener('click', () => {
      el.addHabitForm.classList.add('hidden');
      el.addHabitForm.reset();
    });
    el.addHabitForm.addEventListener('submit', (e) => {
      e.preventDefault();
      const name = el.newHabitName.value.trim();
      if (!name) return;
      const newHabit = {
        id: 'h_' + Date.now(),
        name,
        category: el.newHabitCategory.value,
        target: el.newHabitTarget.value.trim() || 'Daily'
      };
      state.habits.push(newHabit);
      el.addHabitForm.reset();
      el.addHabitForm.classList.add('hidden');
      commitEntry();
      renderHabits();
      showToast(`Added habit: ${name}`);
    });

    // Mood & Journal
    el.moodSelector.querySelectorAll('.mood-btn').forEach(btn => {
      btn.addEventListener('click', () => {
        const day = getDayRecord(selectedDate);
        day.journal.mood = day.journal.mood === btn.dataset.mood ? '' : btn.dataset.mood;
        renderJournal();
        commitEntry();
      });
    });

    const bindJournalInput = (inputEl, field) => {
      inputEl.addEventListener('input', () => {
        const day = getDayRecord(selectedDate);
        day.journal[field] = inputEl.value;
        commitEntryDebounced();
      });
    };
    bindJournalInput(el.journalGratitude, 'gratitude');
    bindJournalInput(el.journalReflection, 'reflection');
    bindJournalInput(el.journalDua, 'dua');

    // Excel Controls
    el.btnLinkExcel.addEventListener('click', handleLinkOrExportClick);
    el.btnReconnectExcel.addEventListener('click', reconnectSavedHandle);
    el.btnExportExcel.addEventListener('click', () => downloadWorkbook(true));
    el.inputImportExcel.addEventListener('change', handleImportExcel);

    el.chkAutoDownload.addEventListener('change', () => {
      state.settings.autoDownload = el.chkAutoDownload.checked;
      saveStateLocal();
      showToast(state.settings.autoDownload ? 'Auto-download .xlsx enabled' : 'Auto-download .xlsx disabled');
    });

    el.btnDismissBanner.addEventListener('click', () => {
      el.syncBanner.classList.add('hidden');
      state.settings.bannerDismissed = true;
      saveStateLocal();
    });

    // Theme
    el.btnThemeToggle.addEventListener('click', () => {
      const next = document.documentElement.getAttribute('data-theme') === 'dark' ? 'light' : 'dark';
      state.settings.theme = next;
      applyTheme(next);
      saveStateLocal();
    });

    // Data Backup / Restore / Reset
    el.btnBackupJson.addEventListener('click', handleBackupJson);
    el.inputRestoreJson.addEventListener('change', handleRestoreJson);
    el.btnResetData.addEventListener('click', handleResetData);

    // Excel Preview Sheet Tabs
    el.sheetTabs.querySelectorAll('button').forEach(btn => {
      btn.addEventListener('click', () => {
        activeExcelSheet = btn.dataset.sheet;
        el.sheetTabs.querySelectorAll('button').forEach(b => {
          b.classList.toggle('btn-primary', b === btn);
          b.classList.toggle('btn-outline', b !== btn);
        });
        renderExcelPreview();
      });
    });
  }

  function applyTheme(theme) {
    document.documentElement.setAttribute('data-theme', theme);
    el.iconSun.classList.toggle('hidden', theme !== 'dark');
    el.iconMoon.classList.toggle('hidden', theme === 'dark');
  }

  // --- Commit & Auto-Sync to Excel ---
  function commitEntry() {
    saveStateLocal();
    renderSummaryStrip();
    syncToExcelIfConfigured();
  }

  function commitEntryDebounced() {
    saveStateLocal();
    clearTimeout(syncDebounceTimer);
    syncDebounceTimer = setTimeout(() => {
      renderSummaryStrip();
      syncToExcelIfConfigured();
    }, 600);
  }

  async function syncToExcelIfConfigured() {
    if (linkedFileHandle) {
      await writeWorkbookToHandle(linkedFileHandle);
    } else if (state.settings.autoDownload) {
      downloadWorkbook(false);
    }
    if (document.getElementById('panel-excel').classList.contains('active')) {
      renderExcelPreview();
    }
  }

  // --- Rendering ---
  function renderAll() {
    el.hijriDate.textContent = formatHijri(selectedDate);
    renderSalah();
    renderHabits();
    renderJournal();
    renderSummaryStrip();
    if (document.getElementById('panel-analytics').classList.contains('active')) {
      renderAnalytics();
    }
    if (document.getElementById('panel-excel').classList.contains('active')) {
      renderExcelPreview();
    }
  }

  function renderSalah() {
    const day = getDayRecord(selectedDate);
    el.salahList.innerHTML = '';

    PRAYERS.forEach(p => {
      const currentStatus = day.salah[p.key] || 'Not Logged';
      const row = document.createElement('div');
      row.className = 'salah-row';

      const nameGroup = document.createElement('div');
      nameGroup.className = 'salah-name-group';
      nameGroup.innerHTML = `<span class="salah-name">${p.key}</span><span class="salah-arabic">${p.arabic}</span>`;

      const pills = document.createElement('div');
      pills.className = 'salah-status-pills';

      PRAYER_STATUSES.forEach(status => {
        const btn = document.createElement('button');
        btn.type = 'button';
        btn.className = 'status-btn' + (currentStatus === status ? ' active' : '');
        btn.dataset.status = status;
        btn.textContent = status;
        btn.addEventListener('click', () => {
          day.salah[p.key] = currentStatus === status ? 'Not Logged' : status;
          renderSalah();
          commitEntry();
        });
        pills.appendChild(btn);
      });

      row.appendChild(nameGroup);
      row.appendChild(pills);
      el.salahList.appendChild(row);
    });

    el.chkSunnah.checked = Boolean(day.salah.sunnah);
    el.chkWitr.checked = Boolean(day.salah.witr);
    el.chkTahajjud.checked = Boolean(day.salah.tahajjud);
    el.chkDuha.checked = Boolean(day.salah.duha);
    el.salahNotes.value = day.salah.notes || '';

    const completedCount = countSalahCompleted(day.salah);
    el.salahDayBadge.textContent = `${Math.round((completedCount / 5) * 100)}%`;
  }

  function renderHabits() {
    const day = getDayRecord(selectedDate);
    el.habitList.innerHTML = '';

    if (state.habits.length === 0) {
      el.habitList.innerHTML = `<p class="card-desc">No habits yet. Click "+ Add Habit" to create one.</p>`;
      return;
    }

    state.habits.forEach(habit => {
      const entry = day.habits[habit.id] || { completed: false, value: '' };
      const item = document.createElement('div');
      item.className = 'habit-item' + (entry.completed ? ' completed' : '');

      const left = document.createElement('div');
      left.className = 'habit-left';

      const cb = document.createElement('input');
      cb.type = 'checkbox';
      cb.className = 'habit-checkbox';
      cb.checked = Boolean(entry.completed);
      cb.addEventListener('change', () => {
        day.habits[habit.id] = { ...entry, completed: cb.checked };
        renderHabits();
        commitEntry();
      });

      const info = document.createElement('div');
      info.className = 'habit-info';
      info.innerHTML = `
        <span class="habit-title">${escapeHtml(habit.name)}</span>
        <div class="habit-meta">
          <span class="cat-badge">${escapeHtml(habit.category)}</span>
          <span>Target: ${escapeHtml(habit.target)}</span>
        </div>
      `;

      left.appendChild(cb);
      left.appendChild(info);

      const right = document.createElement('div');
      right.className = 'habit-right';

      const valInput = document.createElement('input');
      valInput.type = 'text';
      valInput.className = 'habit-val-input';
      valInput.placeholder = 'Qty/Note';
      valInput.value = entry.value || '';
      valInput.addEventListener('input', () => {
        day.habits[habit.id] = { ...entry, completed: cb.checked, value: valInput.value };
        commitEntryDebounced();
      });

      const delBtn = document.createElement('button');
      delBtn.type = 'button';
      delBtn.className = 'btn-delete-habit';
      delBtn.title = 'Remove habit';
      delBtn.innerHTML = '&times;';
      delBtn.addEventListener('click', () => {
        state.habits = state.habits.filter(h => h.id !== habit.id);
        renderHabits();
        commitEntry();
        showToast(`Removed habit: ${habit.name}`);
      });

      right.appendChild(valInput);
      right.appendChild(delBtn);

      item.appendChild(left);
      item.appendChild(right);
      el.habitList.appendChild(item);
    });
  }

  function renderJournal() {
    const day = getDayRecord(selectedDate);
    el.moodSelector.querySelectorAll('.mood-btn').forEach(btn => {
      btn.classList.toggle('active', day.journal.mood === btn.dataset.mood);
    });
    el.journalGratitude.value = day.journal.gratitude || '';
    el.journalReflection.value = day.journal.reflection || '';
    el.journalDua.value = day.journal.dua || '';
  }

  function renderSummaryStrip() {
    const day = getDayRecord(selectedDate);
    const salahDone = countSalahCompleted(day.salah);
    const habitsDone = state.habits.filter(h => day.habits[h.id]?.completed).length;

    el.todaySalahScore.textContent = `${salahDone} / 5`;
    el.todayHabitsScore.textContent = `${habitsDone} / ${state.habits.length}`;

    const streaks = calculateStreaks();
    el.currentStreakVal.textContent = `${streaks.current} day${streaks.current === 1 ? '' : 's'}`;

    if (state.lastSyncedAt) {
      const dt = new Date(state.lastSyncedAt);
      el.lastSyncVal.textContent = dt.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
    } else {
      el.lastSyncVal.textContent = 'Local only';
    }
  }

  function countSalahCompleted(salah) {
    return PRAYERS.filter(p => {
      const s = salah[p.key];
      return s === 'Jamaah' || s === 'On Time' || s === 'Qada';
    }).length;
  }

  function isFullSalahOnTimeDay(salah) {
    return PRAYERS.every(p => salah[p.key] === 'Jamaah' || salah[p.key] === 'On Time');
  }

  function calculateStreaks() {
    const today = getTodayISO();
    let current = 0;
    let checkDate = today;

    if (!state.days[today] || !isFullSalahOnTimeDay(state.days[today].salah)) {
      checkDate = shiftDate(today, -1);
    }

    while (state.days[checkDate] && isFullSalahOnTimeDay(state.days[checkDate].salah)) {
      current++;
      checkDate = shiftDate(checkDate, -1);
    }

    const sortedDates = Object.keys(state.days).sort();
    let best = 0;
    let run = 0;
    let prevDate = null;

    sortedDates.forEach(d => {
      if (isFullSalahOnTimeDay(state.days[d].salah)) {
        if (prevDate && shiftDate(prevDate, 1) === d) {
          run++;
        } else {
          run = 1;
        }
        if (run > best) best = run;
        prevDate = d;
      } else {
        run = 0;
        prevDate = null;
      }
    });

    return { current, best: Math.max(best, current) };
  }

  function renderAnalytics() {
    const dates = Object.keys(state.days).sort();
    el.kpiTotalDays.textContent = dates.length;

    let totalPrayers = 0;
    let onTimeOrJamaah = 0;
    let jamaahCount = 0;

    dates.forEach(d => {
      const s = state.days[d].salah;
      PRAYERS.forEach(p => {
        const status = s[p.key];
        if (status && status !== 'Not Logged') {
          totalPrayers++;
          if (status === 'On Time' || status === 'Jamaah') onTimeOrJamaah++;
          if (status === 'Jamaah') jamaahCount++;
        }
      });
    });

    el.kpiOnTimeRate.textContent = totalPrayers ? `${Math.round((onTimeOrJamaah / totalPrayers) * 100)}%` : '0%';
    el.kpiJamaahRate.textContent = totalPrayers ? `${Math.round((jamaahCount / totalPrayers) * 100)}%` : '0%';
    el.kpiBestStreak.textContent = `${calculateStreaks().best} days`;

    const last14 = [];
    for (let i = 13; i >= 0; i--) {
      last14.push(shiftDate(getTodayISO(), -i));
    }

    let html = `<table class="heatmap-table"><thead><tr><th>Prayer</th>`;
    last14.forEach(d => {
      html += `<th>${d.slice(5)}</th>`;
    });
    html += `</tr></thead><tbody>`;

    PRAYERS.forEach(p => {
      html += `<tr><td>${p.key}</td>`;
      last14.forEach(d => {
        const status = state.days[d]?.salah?.[p.key] || 'Not Logged';
        const cls = status === 'On Time' ? 'OnTime' : status === 'Not Logged' ? 'None' : status;
        const abbr = status === 'Jamaah' ? 'J' : status === 'On Time' ? 'T' : status === 'Qada' ? 'Q' : status === 'Missed' ? 'M' : '–';
        html += `<td><span class="heat-cell heat-${cls}" title="${d} ${p.key}: ${status}">${abbr}</span></td>`;
      });
      html += `</tr>`;
    });
    html += `</tbody></table>`;
    el.salahHeatmap.innerHTML = html;

    el.habitAnalyticsList.innerHTML = '';
    const totalDays = Math.max(dates.length, 1);
    state.habits.forEach(h => {
      const doneCount = dates.filter(d => state.days[d]?.habits?.[h.id]?.completed).length;
      const pct = dates.length ? Math.round((doneCount / totalDays) * 100) : 0;
      const row = document.createElement('div');
      row.className = 'habit-bar-row';
      row.innerHTML = `
        <div class="habit-bar-head">
          <span>${escapeHtml(h.name)} <small class="cat-badge">${escapeHtml(h.category)}</small></span>
          <span>${doneCount} / ${dates.length} days (${pct}%)</span>
        </div>
        <div class="progress-track">
          <div class="progress-fill" style="width: ${pct}%"></div>
        </div>
      `;
      el.habitAnalyticsList.appendChild(row);
    });
  }

  // --- Excel Data Builders ---
  function buildSheetRows() {
    const dates = Object.keys(state.days).sort((a, b) => b.localeCompare(a));

    const salahRows = dates.map(d => {
      const s = state.days[d].salah;
      const score = countSalahCompleted(s);
      return {
        Date: d,
        Fajr: s.Fajr || 'Not Logged',
        Dhuhr: s.Dhuhr || 'Not Logged',
        Asr: s.Asr || 'Not Logged',
        Maghrib: s.Maghrib || 'Not Logged',
        Isha: s.Isha || 'Not Logged',
        Sunnah_Rawatib: s.sunnah ? 'Yes' : 'No',
        Witr: s.witr ? 'Yes' : 'No',
        Tahajjud: s.tahajjud ? 'Yes' : 'No',
        Duha: s.duha ? 'Yes' : 'No',
        Daily_Score: `${score}/5`,
        Notes: s.notes || ''
      };
    });

    const habitRows = [];
    dates.forEach(d => {
      const dayHabits = state.days[d].habits || {};
      state.habits.forEach(h => {
        const entry = dayHabits[h.id];
        if (entry && (entry.completed || entry.value)) {
          habitRows.push({
            Date: d,
            Habit_ID: h.id,
            Habit_Name: h.name,
            Category: h.category,
            Target: h.target,
            Completed: entry.completed ? 'Yes' : 'No',
            Progress_Value: entry.value || ''
          });
        }
      });
    });

    const journalRows = dates
      .filter(d => {
        const j = state.days[d].journal;
        return j && (j.mood || j.gratitude || j.reflection || j.dua);
      })
      .map(d => {
        const j = state.days[d].journal;
        return {
          Date: d,
          Mood: j.mood || '',
          Gratitude: j.gratitude || '',
          Reflection: j.reflection || '',
          Dua_Focus: j.dua || ''
        };
      });

    const streaks = calculateStreaks();
    const summaryRows = [
      { Metric: 'Total Days Logged', Value: dates.length },
      { Metric: 'Current Salah Streak (Days)', Value: streaks.current },
      { Metric: 'Best Salah Streak (Days)', Value: streaks.best },
      { Metric: 'Active Habits Tracked', Value: state.habits.length },
      { Metric: 'Last Updated', Value: new Date().toLocaleString() }
    ];

    return {
      Salah_Log: salahRows,
      Personal_Improvement: habitRows,
      Daily_Journal: journalRows,
      Summary: summaryRows
    };
  }

  function renderExcelPreview() {
    const sheets = buildSheetRows();
    const rows = sheets[activeExcelSheet] || [];

    if (rows.length === 0) {
      el.excelPreviewTable.innerHTML = `<p style="padding: 20px; margin: 0; color: var(--text-muted);">No entries recorded for <strong>${activeExcelSheet}</strong> yet. Log a prayer, habit, or reflection in Today's Log.</p>`;
      return;
    }

    const headers = Object.keys(rows[0]);
    let html = `<table class="excel-table"><thead><tr>`;
    headers.forEach(h => { html += `<th>${escapeHtml(h)}</th>`; });
    html += `</tr></thead><tbody>`;

    rows.forEach(r => {
      html += `<tr>`;
      headers.forEach(h => {
        html += `<td title="${escapeHtml(String(r[h]))}">${escapeHtml(String(r[h]))}</td>`;
      });
      html += `</tr>`;
    });

    html += `</tbody></table>`;
    el.excelPreviewTable.innerHTML = html;
  }

  function buildXLSXWorkbook() {
    if (typeof window.XLSX === 'undefined') {
      return null;
    }
    const sheets = buildSheetRows();
    const wb = window.XLSX.utils.book_new();

    const addSheet = (name, data, fallbackHeaders) => {
      const ws = data.length
        ? window.XLSX.utils.json_to_sheet(data)
        : window.XLSX.utils.aoa_to_sheet([fallbackHeaders]);
      ws['!cols'] = (data.length ? Object.keys(data[0]) : fallbackHeaders).map(k => ({
        wch: Math.max(k.length + 4, 14)
      }));
      window.XLSX.utils.book_append_sheet(wb, ws, name);
    };

    addSheet('Salah_Log', sheets.Salah_Log, ['Date', 'Fajr', 'Dhuhr', 'Asr', 'Maghrib', 'Isha', 'Sunnah_Rawatib', 'Witr', 'Tahajjud', 'Duha', 'Daily_Score', 'Notes']);
    addSheet('Personal_Improvement', sheets.Personal_Improvement, ['Date', 'Habit_ID', 'Habit_Name', 'Category', 'Target', 'Completed', 'Progress_Value']);
    addSheet('Daily_Journal', sheets.Daily_Journal, ['Date', 'Mood', 'Gratitude', 'Reflection', 'Dua_Focus']);
    addSheet('Summary', sheets.Summary, ['Metric', 'Value']);

    return wb;
  }

  function getWorkbookBytes() {
    const wb = buildXLSXWorkbook();
    if (wb) {
      return window.XLSX.write(wb, { bookType: 'xlsx', type: 'array' });
    }
    return buildOfflineXlsxBytes();
  }

  function downloadWorkbook(notify = true) {
    const data = getWorkbookBytes();
    const filename = `salah-personal-tracker-${getTodayISO()}.xlsx`;
    const blob = new Blob([data], {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);

    state.lastSyncedAt = new Date().toISOString();
    saveStateLocal();
    renderSummaryStrip();
    if (notify) showToast(`Downloaded ${filename}`);
  }

  // --- File System Access API (Live Excel Sync) ---
  function supportsFileSystemAccess() {
    return typeof window.showSaveFilePicker === 'function' && window.isSecureContext;
  }

  async function handleLinkOrExportClick() {
    if (!supportsFileSystemAccess()) {
      downloadWorkbook(true);
      return;
    }

    try {
      const handle = await window.showSaveFilePicker({
        suggestedName: 'salah-personal-tracker.xlsx',
        types: [{
          description: 'Excel Workbook',
          accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'] }
        }]
      });
      linkedFileHandle = handle;
      await saveHandleToIDB(handle);
      await writeWorkbookToHandle(handle);
      updateExcelStatusUI(true, handle.name);
      showToast(`Linked & synced to ${handle.name}`);
    } catch (err) {
      if (err.name !== 'AbortError') {
        console.error('File link failed:', err);
        showToast('Could not link file. Try Export .xlsx instead.');
      }
    }
  }

  async function writeWorkbookToHandle(handle) {
    try {
      const data = getWorkbookBytes();
      const writable = await handle.createWritable();
      await writable.write(new Blob([data], {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
      }));
      await writable.close();

      state.lastSyncedAt = new Date().toISOString();
      saveStateLocal();
      renderSummaryStrip();
      updateExcelStatusUI(true, handle.name);
    } catch (err) {
      console.error('Write to Excel failed:', err);
      updateExcelStatusUI(false, handle.name, true);
    }
  }

  async function checkSavedFileHandle() {
    try {
      const handle = await getHandleFromIDB();
      if (!handle) return;
      const perm = await handle.queryPermission({ mode: 'readwrite' });
      if (perm === 'granted') {
        linkedFileHandle = handle;
        updateExcelStatusUI(true, handle.name);
      } else {
        updateExcelStatusUI(false, handle.name, true);
      }
    } catch (e) {
      console.warn('IndexedDB handle check skipped:', e);
    }
  }

  async function reconnectSavedHandle() {
    try {
      const handle = await getHandleFromIDB();
      if (!handle) return;
      const perm = await handle.requestPermission({ mode: 'readwrite' });
      if (perm === 'granted') {
        linkedFileHandle = handle;
        await writeWorkbookToHandle(handle);
        showToast(`Reconnected to ${handle.name}`);
      }
    } catch (err) {
      console.error('Reconnect failed:', err);
    }
  }

  function updateExcelStatusUI(isSynced, fileName = '', needsReconnect = false) {
    if (isSynced) {
      el.excelStatusDot.classList.add('synced');
      el.excelStatusText.textContent = `Synced: ${fileName}`;
      el.btnLinkExcel.textContent = 'Change File';
      el.btnReconnectExcel.classList.add('hidden');
    } else if (needsReconnect && fileName) {
      el.excelStatusDot.classList.remove('synced');
      el.excelStatusText.textContent = `Paused: ${fileName}`;
      el.btnReconnectExcel.classList.remove('hidden');
    } else {
      el.excelStatusDot.classList.remove('synced');
      el.excelStatusText.textContent = 'Excel: Not Linked';
      el.btnReconnectExcel.classList.add('hidden');
    }
  }

  // --- Import .xlsx ---
  async function handleImportExcel(e) {
    const file = e.target.files?.[0];
    if (!file) return;
    if (typeof window.XLSX === 'undefined') {
      showToast('Excel library not loaded.');
      return;
    }

    try {
      const buf = await file.arrayBuffer();
      const wb = window.XLSX.read(buf, { type: 'array' });

      if (wb.Sheets['Salah_Log']) {
        const rows = window.XLSX.utils.sheet_to_json(wb.Sheets['Salah_Log']);
        rows.forEach(r => {
          if (!r.Date) return;
          const day = getDayRecord(String(r.Date).slice(0, 10));
          PRAYERS.forEach(p => {
            if (r[p.key]) day.salah[p.key] = r[p.key];
          });
          day.salah.sunnah = r.Sunnah_Rawatib === 'Yes';
          day.salah.witr = r.Witr === 'Yes';
          day.salah.tahajjud = r.Tahajjud === 'Yes';
          day.salah.duha = r.Duha === 'Yes';
          if (r.Notes) day.salah.notes = String(r.Notes);
        });
      }

      if (wb.Sheets['Personal_Improvement']) {
        const rows = window.XLSX.utils.sheet_to_json(wb.Sheets['Personal_Improvement']);
        rows.forEach(r => {
          if (!r.Date || !r.Habit_Name) return;
          const dateStr = String(r.Date).slice(0, 10);
          const day = getDayRecord(dateStr);
          const hid = r.Habit_ID || ('h_' + r.Habit_Name.toLowerCase().replace(/[^a-z0-9]+/g, '_'));
          if (!state.habits.some(h => h.id === hid)) {
            state.habits.push({
              id: hid,
              name: String(r.Habit_Name),
              category: r.Category || 'Spiritual',
              target: r.Target || 'Daily'
            });
          }
          day.habits[hid] = {
            completed: r.Completed === 'Yes',
            value: r.Progress_Value ? String(r.Progress_Value) : ''
          };
        });
      }

      if (wb.Sheets['Daily_Journal']) {
        const rows = window.XLSX.utils.sheet_to_json(wb.Sheets['Daily_Journal']);
        rows.forEach(r => {
          if (!r.Date) return;
          const day = getDayRecord(String(r.Date).slice(0, 10));
          day.journal.mood = r.Mood || '';
          day.journal.gratitude = r.Gratitude || '';
          day.journal.reflection = r.Reflection || '';
          day.journal.dua = r.Dua_Focus || '';
        });
      }

      saveStateLocal();
      renderAll();
      showToast(`Imported data from ${file.name}`);
    } catch (err) {
      console.error('Import failed:', err);
      showToast('Failed to read Excel file. Make sure it is a valid .xlsx.');
    } finally {
      e.target.value = '';
    }
  }

  // --- IndexedDB helpers for persisting FileSystemFileHandle ---
  function openHandleDB() {
    return new Promise((resolve, reject) => {
      const req = indexedDB.open(IDB_NAME, 1);
      req.onupgradeneeded = () => req.result.createObjectStore(IDB_STORE);
      req.onsuccess = () => resolve(req.result);
      req.onerror = () => reject(req.error);
    });
  }

  async function saveHandleToIDB(handle) {
    const db = await openHandleDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(IDB_STORE, 'readwrite');
      tx.objectStore(IDB_STORE).put(handle, HANDLE_KEY);
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error);
    });
  }

  async function getHandleFromIDB() {
    const db = await openHandleDB();
    return new Promise((resolve, reject) => {
      const tx = db.transaction(IDB_STORE, 'readonly');
      const req = tx.objectStore(IDB_STORE).get(HANDLE_KEY);
      req.onsuccess = () => resolve(req.result || null);
      req.onerror = () => reject(req.error);
    });
  }

  // --- PWA Service Worker ---
  function registerServiceWorker() {
    if ('serviceWorker' in navigator && (location.protocol === 'http:' || location.protocol === 'https:')) {
      navigator.serviceWorker.register('./sw.js').catch((err) => {
        console.warn('Service Worker registration skipped:', err);
      });
    }
  }

  // --- JSON Backup / Restore / Reset ---
  function handleBackupJson() {
    const blob = new Blob([JSON.stringify(state, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `mizan-backup-${getTodayISO()}.json`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    showToast('Downloaded JSON backup');
  }

  async function handleRestoreJson(e) {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const parsed = JSON.parse(await file.text());
      if (!parsed || typeof parsed !== 'object' || typeof parsed.days !== 'object') {
        throw new Error('Invalid backup structure');
      }
      state = {
        habits: Array.isArray(parsed.habits) && parsed.habits.length ? parsed.habits : [...DEFAULT_HABITS],
        days: parsed.days || {},
        settings: { ...state.settings, ...(parsed.settings || {}) },
        lastSyncedAt: parsed.lastSyncedAt || null
      };
      saveStateLocal();
      applyTheme(state.settings.theme || 'light');
      renderAll();
      syncToExcelIfConfigured();
      showToast(`Restored backup from ${file.name}`);
    } catch (err) {
      console.error('Restore failed:', err);
      showToast('Invalid JSON backup file.');
    } finally {
      e.target.value = '';
    }
  }

  function handleResetData() {
    const confirmed = window.confirm('Reset all Salah, habit, and journal data stored in this browser? Make sure you have exported your Excel or JSON backup first.');
    if (!confirmed) return;
    localStorage.removeItem(STORAGE_KEY);
    state = {
      habits: [...DEFAULT_HABITS],
      days: {},
      settings: { theme: state.settings.theme || 'light', autoDownload: false, bannerDismissed: false },
      lastSyncedAt: null
    };
    saveStateLocal();
    renderAll();
    showToast('All local data has been reset');
  }

  // --- Zero-Dependency Offline .xlsx (OOXML ZIP) Fallback ---
  function buildOfflineXlsxBytes() {
    const sheets = buildSheetRows();
    const sheetDefs = [
      { name: 'Salah_Log', rows: sheets.Salah_Log, headers: ['Date', 'Fajr', 'Dhuhr', 'Asr', 'Maghrib', 'Isha', 'Sunnah_Rawatib', 'Witr', 'Tahajjud', 'Duha', 'Daily_Score', 'Notes'] },
      { name: 'Personal_Improvement', rows: sheets.Personal_Improvement, headers: ['Date', 'Habit_ID', 'Habit_Name', 'Category', 'Target', 'Completed', 'Progress_Value'] },
      { name: 'Daily_Journal', rows: sheets.Daily_Journal, headers: ['Date', 'Mood', 'Gratitude', 'Reflection', 'Dua_Focus'] },
      { name: 'Summary', rows: sheets.Summary, headers: ['Metric', 'Value'] }
    ];

    const colName = (idx) => {
      let s = '';
      let n = idx + 1;
      while (n > 0) {
        const r = (n - 1) % 26;
        s = String.fromCharCode(65 + r) + s;
        n = Math.floor((n - 1) / 26);
      }
      return s;
    };

    const xmlEsc = (v) => String(v ?? '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;')
      .replace(/'/g, '&apos;');

    const buildSheetXml = (def) => {
      const headers = def.rows.length ? Object.keys(def.rows[0]) : def.headers;
      const allRows = [headers, ...def.rows.map(r => headers.map(h => r[h] ?? ''))];
      const rowsXml = allRows.map((row, rIdx) => {
        const cells = row.map((val, cIdx) => {
          const ref = `${colName(cIdx)}${rIdx + 1}`;
          if (typeof val === 'number' && Number.isFinite(val)) {
            return `<c r="${ref}"><v>${val}</v></c>`;
          }
          return `<c r="${ref}" t="inlineStr"><is><t>${xmlEsc(val)}</t></is></c>`;
        }).join('');
        return `<row r="${rIdx + 1}">${cells}</row>`;
      }).join('');
      return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rowsXml}</sheetData></worksheet>`;
    };

    const files = [
      {
        name: '[Content_Types].xml',
        content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>${sheetDefs.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`
      },
      {
        name: '_rels/.rels',
        content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`
      },
      {
        name: 'xl/workbook.xml',
        content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>${sheetDefs.map((s, i) => `<sheet name="${xmlEsc(s.name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('')}</sheets></workbook>`
      },
      {
        name: 'xl/_rels/workbook.xml.rels',
        content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${sheetDefs.map((_, i) => `<Relationship Id="rId${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('')}</Relationships>`
      },
      ...sheetDefs.map((def, i) => ({
        name: `xl/worksheets/sheet${i + 1}.xml`,
        content: buildSheetXml(def)
      }))
    ];

    return buildStoredZip(files);
  }

  function buildStoredZip(entries) {
    const enc = new TextEncoder();
    const crcTable = new Uint32Array(256);
    for (let i = 0; i < 256; i++) {
      let c = i;
      for (let k = 0; k < 8; k++) c = (c & 1) ? (0xedb88320 ^ (c >>> 1)) : (c >>> 1);
      crcTable[i] = c >>> 0;
    }
    const crc32 = (bytes) => {
      let c = 0xffffffff;
      for (let i = 0; i < bytes.length; i++) c = crcTable[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
      return (c ^ 0xffffffff) >>> 0;
    };

    const localParts = [];
    const centralParts = [];
    let offset = 0;

    entries.forEach((entry) => {
      const nameBytes = enc.encode(entry.name);
      const dataBytes = enc.encode(entry.content);
      const crc = crc32(dataBytes);

      const lh = new ArrayBuffer(30 + nameBytes.length);
      const lv = new DataView(lh);
      lv.setUint32(0, 0x04034b50, true);
      lv.setUint16(4, 20, true);
      lv.setUint16(6, 0x0800, true);
      lv.setUint16(8, 0, true);
      lv.setUint16(10, 0, true);
      lv.setUint16(12, 0, true);
      lv.setUint32(14, crc, true);
      lv.setUint32(18, dataBytes.length, true);
      lv.setUint32(22, dataBytes.length, true);
      lv.setUint16(26, nameBytes.length, true);
      lv.setUint16(28, 0, true);
      new Uint8Array(lh, 30).set(nameBytes);

      const ch = new ArrayBuffer(46 + nameBytes.length);
      const cv = new DataView(ch);
      cv.setUint32(0, 0x02014b50, true);
      cv.setUint16(4, 20, true);
      cv.setUint16(6, 20, true);
      cv.setUint16(8, 0x0800, true);
      cv.setUint16(10, 0, true);
      cv.setUint16(12, 0, true);
      cv.setUint16(14, 0, true);
      cv.setUint32(16, crc, true);
      cv.setUint32(20, dataBytes.length, true);
      cv.setUint32(24, dataBytes.length, true);
      cv.setUint16(28, nameBytes.length, true);
      cv.setUint16(30, 0, true);
      cv.setUint16(32, 0, true);
      cv.setUint16(34, 0, true);
      cv.setUint16(36, 0, true);
      cv.setUint32(38, 0, true);
      cv.setUint32(42, offset, true);
      new Uint8Array(ch, 46).set(nameBytes);

      localParts.push(new Uint8Array(lh), dataBytes);
      centralParts.push(new Uint8Array(ch));
      offset += 30 + nameBytes.length + dataBytes.length;
    });

    const centralSize = centralParts.reduce((s, p) => s + p.length, 0);
    const eocd = new ArrayBuffer(22);
    const ev = new DataView(eocd);
    ev.setUint32(0, 0x06054b50, true);
    ev.setUint16(4, 0, true);
    ev.setUint16(6, 0, true);
    ev.setUint16(8, entries.length, true);
    ev.setUint16(10, entries.length, true);
    ev.setUint32(12, centralSize, true);
    ev.setUint32(16, offset, true);
    ev.setUint16(20, 0, true);

    const totalLen = offset + centralSize + 22;
    const out = new Uint8Array(totalLen);
    let pos = 0;
    [...localParts, ...centralParts, new Uint8Array(eocd)].forEach((part) => {
      out.set(part, pos);
      pos += part.length;
    });
    return out;
  }

  // --- Utilities ---
  function showToast(msg) {
    el.toast.textContent = msg;
    el.toast.classList.add('show');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.toast.classList.remove('show'), 2800);
  }

  function escapeHtml(str) {
    return str
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  document.addEventListener('DOMContentLoaded', init);
})();
