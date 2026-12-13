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
  const VALID_SALAH_STATUSES = new Set([...PRAYER_STATUSES, 'Not Logged']);
  const CAT_KEY_MAP = {
    Spiritual: 'catSpiritual',
    Knowledge: 'catKnowledge',
    Health: 'catHealth',
    Character: 'catCharacter',
    Productivity: 'catProductivity'
  };

  const DEFAULT_HABITS = [
    { id: 'h_quran', name: 'Quran Reading', category: 'Spiritual', target: '4 pages' },
    { id: 'h_adhkar', name: 'Morning & Evening Adhkar', category: 'Spiritual', target: '2x daily' },
    { id: 'h_sadaqah', name: 'Sadaqah or Act of Kindness', category: 'Character', target: '1 daily' },
    { id: 'h_health', name: 'Exercise / Walk', category: 'Health', target: '20 min' },
    { id: 'h_learning', name: 'Beneficial Reading / Study', category: 'Knowledge', target: '20 min' },
    { id: 'h_speech', name: 'Guard Tongue & Lower Gaze', category: 'Character', target: 'Mindful' }
  ];

  const I18N = {
    en: {
      brandTitle: 'Master Cottage',
      brandSubtitle: 'Salah Tracker & Personal Improvement',
      exportXlsx: 'Export .xlsx',
      importXlsx: 'Import .xlsx',
      tabToday: "Today's Log",
      tabAnalytics: 'Analytics & Streaks',
      tabExcel: 'Excel Data Preview',
      btnToday: 'Today',
      syncBannerText: '<strong>100% Client-Side Excel Storage:</strong> Click <em>"Link Excel File"</em> to choose or create an <code>.xlsx</code> file on your computer. Every Salah, habit, or reflection entry will automatically save straight into your Excel workbook.',
      fsApiFallback: ' (Your browser doesn\'t support direct file writing—your data is saved locally and you can export <code>.xlsx</code> anytime or enable Auto-Download below.)',
      autoDownload: 'Auto-download .xlsx on entry',
      statTodaySalah: "Today's Salah",
      statHabitsDone: 'Habits Done',
      statCurrentStreak: 'Current Streak',
      statLastSync: 'Last Excel Sync',
      localOnly: 'Local only',
      dailySalahTitle: 'Daily Salah',
      dailySalahDesc: 'Tap your prayer status. Changes save & sync to Excel immediately.',
      naflHeading: 'Sunnah & Voluntary Prayers',
      naflSunnah: 'Sunnah Rawatib',
      naflWitr: 'Witr',
      naflTahajjud: 'Tahajjud',
      naflDuha: 'Duha',
      salahNotesLabel: 'Prayer Focus / Khushu Note',
      salahNotesPlaceholder: 'e.g., Prayed Fajr in Jamaah, focused on Surah Al-Mulk...',
      personalImpTitle: 'Personal Improvement',
      personalImpDesc: 'Track daily spiritual, health, character & learning habits.',
      btnAddHabit: '+ Add Habit',
      newHabitPlaceholder: 'Habit name (e.g., Read 4 pages Quran)',
      newHabitTargetPlaceholder: 'Daily target (e.g., 20 min, 4 pages)',
      btnSaveHabit: 'Save Habit',
      btnUpdateHabit: 'Update Habit',
      btnCancel: 'Cancel',
      catAll: 'All',
      catSpiritual: 'Spiritual',
      catKnowledge: 'Knowledge',
      catHealth: 'Health',
      catCharacter: 'Character',
      catProductivity: 'Productivity',
      btnMarkAllOnTime: 'All On Time',
      btnClearDay: 'Clear',
      showArchived: 'Archived Habits ({n})',
      restoreHabit: 'Restore',
      restoreDefaults: 'Restore Default Habits',
      prayerBreakdownTitle: 'Prayer-by-Prayer Consistency',
      prayerBreakdownDesc: 'On-time & Jamaah rate for each of the 5 daily prayers.',
      excelSearchPlaceholder: 'Filter rows by date or text...',
      btnExportCsv: 'Export CSV',
      rowsUnit: 'rows',
      hijriTitle: 'Approximate Hijri Date',
      dismissBanner: 'Dismiss banner',
      savingLabel: 'Saving...',
      onlineLabel: 'Online',
      offlineLabel: 'Offline (Local Mode)',
      storageStatsText: '{days} days logged • {habits} habits',
      noAnalyticsYet: 'Log your first prayer or habit in Today\'s Log to see analytics here.',
      toastMarkedAllOnTime: 'Marked all 5 prayers On Time',
      toastClearedSalah: 'Cleared Salah log for this day',
      toastRestoredHabit: 'Restored habit: {name}',
      toastRestoredDefaults: 'Restored default habits',
      toastExportedCsv: 'Downloaded {file}',
      toastQuotaExceeded: 'Browser storage is full! Please export .xlsx or JSON and free up space.',
      toastCopiedYesterday: 'Copied yesterday\'s habit completions',
      toastNothingYesterday: 'No habits logged yesterday to copy',
      toastCheckedAllHabits: 'Checked all visible habits',
      toastMarkedJamaah: 'Marked remaining prayers as Jamaah',
      skipToContent: 'Skip to content',
      btnInstallApp: 'Install App',
      swUpdateText: 'A new version of Master Cottage Salah Tracker is available.',
      btnReloadUpdate: 'Reload Now',
      backupReminderText: 'You have logged {days} days without a recent Excel/JSON backup.',
      btnMarkRemainingJamaah: '+ Jamaah',
      btnPrint: 'Print',
      btnCopyYesterdayHabits: 'Copy Yesterday',
      btnCheckAllHabits: 'Check All',
      btnNextPrompt: 'Next Prompt',
      weeklyCompareTitle: 'Weekly Comparison',
      weeklyCompareDesc: 'Last 7 days vs previous 7 days.',
      scoreTrendTitle: '30-Day Salah Trend',
      scoreTrendDesc: 'Daily prayers completed over the last 30 days.',
      naflSummaryTitle: 'Sunnah & Nafl Totals',
      naflSummaryDesc: 'Voluntary prayers logged across all days.',
      moodDistTitle: 'Mood & Reflection Insights',
      moodDistDesc: 'Emotional check-ins from your Daily Muhasabah.',
      importMerge: 'Import: Merge',
      importReplace: 'Import: Replace',
      btnShowAllRows: 'Show all',
      shortcutsTitle: 'Keyboard Shortcuts & Tips',
      btnUndo: 'Undo',
      relToday: 'Today',
      relYesterday: 'Yesterday',
      customBadge: 'Custom',
      defaultBadge: 'Default',
      hasNoteBadge: 'Note',
      kbUsed: '{kb} KB used',
      prevDayTitle: 'Previous day (Alt + ←)',
      nextDayTitle: 'Next day (Alt + →)',
      exportXlsxTitle: 'Download .xlsx workbook',
      importXlsxTitle: 'Import existing .xlsx workbook',
      themeToggleTitle: 'Toggle dark/light theme',
      langToggleTitle: 'Switch language (English / বাংলা)',
      shortcutsHelpTitle: 'Keyboard shortcuts & tips',
      autoDlTitle: 'Automatically download an updated .xlsx file after each entry',
      moveUpTitle: 'Move up',
      moveDownTitle: 'Move down',
      thisWeekSalah: 'This Week Salah On-Time',
      lastWeekSalah: 'Last Week Salah On-Time',
      thisWeekHabits: 'This Week Habits Done',
      lastWeekHabits: 'Last Week Habits Done',
      topHabitLabel: 'Top Habit:',
      focusPrayerLabel: 'Needs Focus:',
      pageLabel: 'Page {p} of {total}',
      journalPrompts: [
        'Which prayer brought you the most peace today?',
        'What is one small blessing you almost overlooked today?',
        'How can you protect your time and heart better tomorrow?'
      ],
      journalTitle: 'Daily Muhasabah & Reflection',
      journalDesc: 'Pause to reflect on your day, express gratitude, and set a sincere intention.',
      moodPeaceful: '😌 Peaceful',
      moodGrateful: '🤲 Grateful',
      moodFocused: '🎯 Focused',
      moodTired: '😴 Tired',
      moodStruggling: '🌧 Struggling',
      labelGratitude: 'Alhamdulillah (Gratitude)',
      phGratitude: 'What blessings are you grateful for today?',
      labelReflection: 'Muhasabah (Self-Reflection & Lessons)',
      phReflection: 'What went well? What can I improve tomorrow?',
      labelDua: "Dua & Tomorrow's Intention",
      phDua: 'A sincere Dua or key goal for tomorrow...',
      kpiDaysLogged: 'Days Logged',
      kpiOnTimeRate: 'On-Time / Jamaah Rate',
      kpiJamaahRate: 'Jamaah Rate',
      kpiBestStreak: 'Best Salah Streak',
      heatmapTitle: 'Last 14 Days — Salah Overview',
      heatmapDesc: 'Visual history of your 5 daily prayers across the past two weeks.',
      statusJamaah: 'Jamaah',
      statusOnTime: 'On Time',
      statusQada: 'Qada',
      statusMissed: 'Missed',
      statusNotLogged: 'Not Logged',
      habitAnalyticsTitle: 'Habit Consistency (All Logged Days)',
      habitAnalyticsDesc: 'Completion rate across each of your personal improvement habits.',
      excelPreviewTitle: 'Excel Workbook Preview',
      excelPreviewDesc: 'Live preview of the 3 data sheets written to your <code>.xlsx</code> workbook (+ a Summary sheet).',
      footerNote: 'Master Cottage Salah Tracker — 100% local & private. No data ever leaves your device.',
      btnBackupJson: 'Backup JSON',
      btnRestoreJson: 'Restore JSON',
      btnResetData: 'Reset Data',
      excelNotLinked: 'Excel: Not Linked',
      linkExcelFile: 'Link Excel File',
      openExcel: 'Open .xlsx',
      changeFile: 'Change File',
      reconnect: 'Reconnect',
      syncedPrefix: 'Synced:',
      pausedPrefix: 'Paused:',
      prayerCol: 'Prayer',
      noHabits: 'No habits yet. Click "+ Add Habit" to create one.',
      targetPrefix: 'Target:',
      qtyPlaceholder: 'Qty/Note',
      daySingular: 'day',
      dayPlural: 'days',
      daysUnit: 'days',
      noPreviewRows: 'No entries recorded for <strong>{sheet}</strong> yet. Log a prayer, habit, or reflection in Today\'s Log.',
      confirmReset: 'Reset all Salah, habit, and journal data stored in this browser? Make sure you have exported your Excel or JSON backup first.',
      confirmDeleteHabit: 'Remove "{name}" from your daily list? Past logged history will be preserved in Excel & Analytics.',
      editHabitTitle: 'Edit habit',
      removeHabitTitle: 'Remove habit',
      toastAddedHabit: 'Added habit: {name}',
      toastUpdatedHabit: 'Updated habit: {name}',
      toastRemovedHabit: 'Removed habit: {name}',
      toastAutoDlOn: 'Auto-download .xlsx enabled',
      toastAutoDlOff: 'Auto-download .xlsx disabled',
      toastDownloaded: 'Downloaded {file}',
      toastLinked: 'Linked & synced to {file}',
      toastLinkFailed: 'Could not link file. Try Export .xlsx instead.',
      toastReconnected: 'Reconnected to {file}',
      toastXlsxNotLoaded: 'Excel library not loaded (offline).',
      toastImported: 'Imported data from {file}',
      toastImportFailed: 'Failed to read Excel file. Make sure it is a valid .xlsx.',
      toastBackupJson: 'Downloaded JSON backup',
      toastRestoredJson: 'Restored backup from {file}',
      toastInvalidJson: 'Invalid JSON backup file.',
      toastResetDone: 'All local data has been reset',
      prayers: { Fajr: 'Fajr', Dhuhr: 'Dhuhr', Asr: 'Asr', Maghrib: 'Maghrib', Isha: 'Isha' },
      defaultHabits: {
        h_quran: { name: 'Quran Reading', target: '4 pages' },
        h_adhkar: { name: 'Morning & Evening Adhkar', target: '2x daily' },
        h_sadaqah: { name: 'Sadaqah or Act of Kindness', target: '1 daily' },
        h_health: { name: 'Exercise / Walk', target: '20 min' },
        h_learning: { name: 'Beneficial Reading / Study', target: '20 min' },
        h_speech: { name: 'Guard Tongue & Lower Gaze', target: 'Mindful' }
      }
    },
    bn: {
      brandTitle: 'Master Cottage',
      brandSubtitle: 'সালাহ ট্র্যাকার ও আত্ম-উন্নয়ন',
      exportXlsx: 'এক্সেল ডাউনলোড',
      importXlsx: 'এক্সেল ইমপোর্ট',
      tabToday: 'আজকের লগ',
      tabAnalytics: 'বিশ্লেষণ ও স্ট্রিক',
      tabExcel: 'এক্সেল প্রিভিউ',
      btnToday: 'আজ',
      syncBannerText: '<strong>১০০% লোকাল এক্সেল স্টোরেজ:</strong> আপনার কম্পিউটারে একটি <code>.xlsx</code> ফাইল যুক্ত বা তৈরি করতে <em>"এক্সেল ফাইল যুক্ত করুন"</em> বাটনে ক্লিক করুন। প্রতিটি সালাহ, অভ্যাস বা প্রতিফলন সরাসরি এক্সেলে সেভ হবে।',
      fsApiFallback: ' (আপনার ব্রাউজার সরাসরি ফাইল রাইটিং সাপোর্ট করে না—তথ্য ব্রাউজারে সেভ হচ্ছে এবং আপনি যেকোনো সময় <code>.xlsx</code> ডাউনলোড করতে পারবেন।)',
      autoDownload: 'প্রতি এন্ট্রিতে স্বয়ংক্রিয় .xlsx ডাউনলোড',
      statTodaySalah: 'আজকের সালাহ',
      statHabitsDone: 'সম্পন্ন অভ্যাস',
      statCurrentStreak: 'বর্তমান স্ট্রিক',
      statLastSync: 'সর্বশেষ এক্সেল সিঙ্ক',
      localOnly: 'শুধু লোকাল',
      dailySalahTitle: 'দৈনিক সালাহ',
      dailySalahDesc: 'নামাযের অবস্থা সিলেক্ট করুন। সাথে সাথে সেভ ও এক্সেলে সিঙ্ক হবে।',
      naflHeading: 'সুন্নাত ও নফল নামায',
      naflSunnah: 'সুন্নাতে রাওয়াতিব',
      naflWitr: 'বিতর',
      naflTahajjud: 'তাহাজ্জুদ',
      naflDuha: 'দুহা (চাশত)',
      salahNotesLabel: 'নামাযে মনোযোগ / খুশু নোট',
      salahNotesPlaceholder: 'যেমন: ফজর জামাতে আদায় করেছি, সূরা মুলক তিলাওয়াত...',
      personalImpTitle: 'ব্যক্তিগত উন্নয়ন',
      personalImpDesc: 'দৈনিক আধ্যাত্মিক, স্বাস্থ্য, চরিত্র ও জ্ঞানার্জনের অভ্যাস ট্র্যাক করুন।',
      btnAddHabit: '+ অভ্যাস যোগ করুন',
      newHabitPlaceholder: 'অভ্যাসের নাম (যেমন: ৪ পৃষ্ঠা কুরআন পড়া)',
      newHabitTargetPlaceholder: 'দৈনিক লক্ষ্য (যেমন: ২০ মিনিট, ৪ পৃষ্ঠা)',
      btnSaveHabit: 'সেভ করুন',
      btnUpdateHabit: 'আপডেট করুন',
      btnCancel: 'বাতিল',
      catAll: 'সকল',
      catSpiritual: 'আধ্যাত্মিক',
      catKnowledge: 'জ্ঞান',
      catHealth: 'স্বাস্থ্য',
      catCharacter: 'চরিত্র',
      catProductivity: 'উৎপাদনশীলতা',
      btnMarkAllOnTime: 'সব সময়মতো',
      btnClearDay: 'মুছুন',
      showArchived: 'আর্কাইভ করা অভ্যাস ({n})',
      restoreHabit: 'ফিরিয়ে আনুন',
      restoreDefaults: 'ডিফল্ট অভ্যাস ফিরিয়ে আনুন',
      prayerBreakdownTitle: 'ওয়াক্ত অনুযায়ী ধারাবাহিকতা',
      prayerBreakdownDesc: 'প্রতিটি ৫ ওয়াক্ত নামাযের সময়মতো ও জামাতের হার।',
      excelSearchPlaceholder: 'তারিখ বা লেখা দিয়ে খুঁজুন...',
      btnExportCsv: 'CSV ডাউনলোড',
      rowsUnit: 'সারি',
      hijriTitle: 'আনুমানিক হিজরি তারিখ',
      dismissBanner: 'ব্যানার বন্ধ করুন',
      savingLabel: 'সেভ হচ্ছে...',
      onlineLabel: 'অনলাইন',
      offlineLabel: 'অফলাইন (লোকাল মোড)',
      storageStatsText: '{days} দিন লগ • {habits}টি অভ্যাস',
      noAnalyticsYet: 'বিশ্লেষণ দেখতে আজকের লগে আপনার প্রথম সালাহ বা অভ্যাস যোগ করুন।',
      toastMarkedAllOnTime: '৫ ওয়াক্ত নামায সময়মতো চিহ্নিত হয়েছে',
      toastClearedSalah: 'এই দিনের সালাহ লগ মুছে ফেলা হয়েছে',
      toastRestoredHabit: 'অভ্যাস ফিরিয়ে আনা হয়েছে: {name}',
      toastRestoredDefaults: 'ডিফল্ট অভ্যাস ফিরিয়ে আনা হয়েছে',
      toastExportedCsv: 'ডাউনলোড হয়েছে: {file}',
      toastQuotaExceeded: 'ব্রাউজার স্টোরেজ পূর্ণ! অনুগ্রহ করে .xlsx বা JSON ব্যাকআপ নিন।',
      toastCopiedYesterday: 'গতকালের অভ্যাসগুলো কপি করা হয়েছে',
      toastNothingYesterday: 'গতকালের কোনো অভ্যাস লগ পাওয়া যায়নি',
      toastCheckedAllHabits: 'দৃশ্যমান সকল অভ্যাস সম্পন্ন চিহ্নিত হয়েছে',
      toastMarkedJamaah: 'বাকি নামাযগুলো জামাত হিসেবে চিহ্নিত হয়েছে',
      skipToContent: 'মূল বিষয়বস্তুতে যান',
      btnInstallApp: 'অ্যাপ ইনস্টল',
      swUpdateText: 'Master Cottage সালাহ ট্র্যাকারের নতুন সংস্করণ পাওয়া গেছে।',
      btnReloadUpdate: 'রিলোড করুন',
      backupReminderText: 'আপনি {days} দিন লগ করেছেন—নিরাপত্তার জন্য এক্সেল বা JSON ব্যাকআপ নিন।',
      btnMarkRemainingJamaah: '+ জামাত',
      btnPrint: 'প্রিন্ট',
      btnCopyYesterdayHabits: 'গতকাল কপি',
      btnCheckAllHabits: 'সব টিক দিন',
      btnNextPrompt: 'পরবর্তী প্রশ্ন',
      weeklyCompareTitle: 'সাপ্তাহিক তুলনা',
      weeklyCompareDesc: 'গত ৭ দিন বনাম পূর্ববর্তী ৭ দিন।',
      scoreTrendTitle: '৩০ দিনের সালাহ ধারা',
      scoreTrendDesc: 'গত ৩০ দিনে দৈনিক আদায়কৃত নামায।',
      naflSummaryTitle: 'সুন্নাত ও নফল সারসংক্ষেপ',
      naflSummaryDesc: 'সকল দিনে আদায়কৃত নফল নামায।',
      moodDistTitle: 'মনোভাব ও প্রতিফলন চিত্র',
      moodDistDesc: 'দৈনিক মুহাসাবা থেকে আপনার মানসিক অবস্থা।',
      importMerge: 'ইমপোর্ট: মার্জ',
      importReplace: 'ইমপোর্ট: প্রতিস্থাপন',
      btnShowAllRows: 'সব দেখুন',
      shortcutsTitle: 'কীবোর্ড শর্টকাট ও টিপস',
      btnUndo: 'পূর্বাবস্থা',
      relToday: 'আজ',
      relYesterday: 'গতকাল',
      customBadge: 'কাস্টম',
      defaultBadge: 'ডিফল্ট',
      hasNoteBadge: 'নোট',
      kbUsed: '{kb} KB ব্যবহৃত',
      prevDayTitle: 'আগের দিন (Alt + ←)',
      nextDayTitle: 'পরের দিন (Alt + →)',
      exportXlsxTitle: '.xlsx ফাইল ডাউনলোড করুন',
      importXlsxTitle: 'বিদ্যমান .xlsx ফাইল ইমপোর্ট করুন',
      themeToggleTitle: 'ডার্ক/লাইট থিম পরিবর্তন করুন',
      langToggleTitle: 'ভাষা পরিবর্তন করুন (English / বাংলা)',
      shortcutsHelpTitle: 'কীবোর্ড শর্টকাট ও টিপস',
      autoDlTitle: 'প্রতি এন্ট্রির পর স্বয়ংক্রিয়ভাবে .xlsx ডাউনলোড করুন',
      moveUpTitle: 'উপরে নিন',
      moveDownTitle: 'নিচে নিন',
      thisWeekSalah: 'এই সপ্তাহে সময়মতো সালাহ',
      lastWeekSalah: 'গত সপ্তাহে সময়মতো সালাহ',
      thisWeekHabits: 'এই সপ্তাহে সম্পন্ন অভ্যাস',
      lastWeekHabits: 'গত সপ্তাহে সম্পন্ন অভ্যাস',
      topHabitLabel: 'সেরা অভ্যাস:',
      focusPrayerLabel: 'মনোযোগ প্রয়োজন:',
      pageLabel: 'পৃষ্ঠা {p} / {total}',
      journalPrompts: [
        'আজ কোন নামাযে আপনার হৃদয়ে সবচেয়ে বেশি প্রশান্তি লেগেছে?',
        'আজকের কোন ছোট নিয়ামতের জন্য আপনি বিশেষভাবে কৃতজ্ঞ?',
        'আগামীকাল আপনার সময় ও ঈমান রক্ষায় কোন পরিবর্তন আনতে চান?'
      ],
      journalTitle: 'দৈনিক মুহাসাবা ও আত্মপর্যালোচনা',
      journalDesc: 'দিনের হিসাব নিন, আল্লাহর শুকরিয়া আদায় করুন এবং আগামীকালের নিয়ত করুন।',
      moodPeaceful: '😌 প্রশান্ত',
      moodGrateful: '🤲 কৃতজ্ঞ',
      moodFocused: '🎯 মনোযোগী',
      moodTired: '😴 ক্লান্ত',
      moodStruggling: '🌧 সংগ্রামরত',
      labelGratitude: 'আলহামদুলিল্লাহ (কৃতজ্ঞতা)',
      phGratitude: 'আজ কোন কোন নিয়ামতের জন্য আপনি কৃতজ্ঞ?',
      labelReflection: 'মুহাসাবা (আত্মপর্যালোচনা ও শিক্ষা)',
      phReflection: 'আজ কী ভালো হয়েছে? আগামীকাল কী আরও ভালো করা যায়?',
      labelDua: 'দোয়া ও আগামীকালের নিয়ত',
      phDua: 'একটি আন্তরিক দোয়া বা আগামীকালের মূল লক্ষ্য...',
      kpiDaysLogged: 'মোট দিন',
      kpiOnTimeRate: 'সময়মতো / জামাত হার',
      kpiJamaahRate: 'জামাত হার',
      kpiBestStreak: 'সেরা সালাহ স্ট্রিক',
      heatmapTitle: 'গত ১৪ দিনের সালাহ চিত্র',
      heatmapDesc: 'গত দুই সপ্তাহের ৫ ওয়াক্ত নামাযের ভিজ্যুয়াল ইতিহাস।',
      statusJamaah: 'জামাত',
      statusOnTime: 'সময়মতো',
      statusQada: 'কাযা',
      statusMissed: 'মিস',
      statusNotLogged: 'লগ করা হয়নি',
      habitAnalyticsTitle: 'অভ্যাসের ধারাবাহিকতা (সকল দিন)',
      habitAnalyticsDesc: 'আপনার প্রতিটি ব্যক্তিগত উন্নয়ন অভ্যাসের সম্পন্ন হওয়ার হার।',
      excelPreviewTitle: 'এক্সেল ওয়ার্কবুক প্রিভিউ',
      excelPreviewDesc: 'আপনার <code>.xlsx</code> ফাইলে সেভ হওয়া ৩টি ডাটা শীটের লাইভ প্রিভিউ (+ Summary শীট)।',
      footerNote: 'Master Cottage সালাহ ট্র্যাকার — ১০০% লোকাল ও নিরাপদ। কোনো তথ্য আপনার ডিভাইসের বাইরে যায় না।',
      btnBackupJson: 'JSON ব্যাকআপ',
      btnRestoreJson: 'JSON রিস্টোর',
      btnResetData: 'ডাটা রিসেট',
      excelNotLinked: 'এক্সেল: সংযুক্ত নয়',
      linkExcelFile: 'এক্সেল ফাইল যুক্ত করুন',
      openExcel: 'ফাইল খুলুন',
      changeFile: 'ফাইল পরিবর্তন',
      reconnect: 'পুনঃসংযোগ',
      syncedPrefix: 'সিঙ্ক হয়েছে:',
      pausedPrefix: 'বিরতি:',
      prayerCol: 'নামায',
      noHabits: 'এখনো কোনো অভ্যাস নেই। নতুন যোগ করতে "+ অভ্যাস যোগ করুন" এ ক্লিক করুন।',
      targetPrefix: 'লক্ষ্য:',
      qtyPlaceholder: 'পরিমাণ/নোট',
      daySingular: 'দিন',
      dayPlural: 'দিন',
      daysUnit: 'দিন',
      noPreviewRows: '<strong>{sheet}</strong>-এর জন্য এখনো কোনো এন্ট্রি নেই। আজকের লগ থেকে সালাহ, অভ্যাস বা মুহাসাবা যোগ করুন।',
      confirmReset: 'এই ব্রাউজারে সেভ থাকা সকল সালাহ, অভ্যাস ও জার্নাল ডাটা মুছে ফেলবেন? আগে এক্সেল বা JSON ব্যাকআপ নিয়েছেন কিনা নিশ্চিত করুন।',
      confirmDeleteHabit: 'দৈনিক তালিকা থেকে "{name}" সরিয়ে ফেলবেন? আগের লগ করা তথ্য এক্সেল ও বিশ্লেষণে সংরক্ষিত থাকবে।',
      editHabitTitle: 'সম্পাদনা',
      removeHabitTitle: 'মুছে ফেলুন',
      toastAddedHabit: 'নতুন অভ্যাস যোগ হয়েছে: {name}',
      toastUpdatedHabit: 'অভ্যাস আপডেট হয়েছে: {name}',
      toastRemovedHabit: 'অভ্যাস মুছে ফেলা হয়েছে: {name}',
      toastAutoDlOn: 'স্বয়ংক্রিয় .xlsx ডাউনলোড চালু হয়েছে',
      toastAutoDlOff: 'স্বয়ংক্রিয় .xlsx ডাউনলোড বন্ধ হয়েছে',
      toastDownloaded: 'ডাউনলোড হয়েছে: {file}',
      toastLinked: 'যুক্ত ও সিঙ্ক হয়েছে: {file}',
      toastLinkFailed: 'ফাইল যুক্ত করা যায়নি। Export .xlsx ব্যবহার করুন।',
      toastReconnected: 'পুনঃসংযোগ হয়েছে: {file}',
      toastXlsxNotLoaded: 'এক্সেল লাইব্রেরি লোড হয়নি (অফলাইন)।',
      toastImported: '{file} থেকে ডাটা ইমপোর্ট হয়েছে',
      toastImportFailed: 'এক্সেল ফাইল পড়া যায়নি। সঠিক .xlsx ফাইল কিনা দেখুন।',
      toastBackupJson: 'JSON ব্যাকআপ ডাউনলোড হয়েছে',
      toastRestoredJson: '{file} থেকে ব্যাকআপ রিস্টোর হয়েছে',
      toastInvalidJson: 'সঠিক JSON ব্যাকআপ ফাইল নয়।',
      toastResetDone: 'সকল লোকাল ডাটা রিসেট হয়েছে',
      prayers: { Fajr: 'ফজর', Dhuhr: 'যোহর', Asr: 'আসর', Maghrib: 'মাগরিব', Isha: 'ইশা' },
      defaultHabits: {
        h_quran: { name: 'কুরআন তিলাওয়াত', target: '৪ পৃষ্ঠা' },
        h_adhkar: { name: 'সকাল-সন্ধ্যার যিকর (আযকার)', target: 'দৈনিক ২ বার' },
        h_sadaqah: { name: 'সাদাকাহ বা ভালো কাজ', target: 'দৈনিক ১টি' },
        h_health: { name: 'ব্যায়াম / হাঁটা', target: '২০ মিনিট' },
        h_learning: { name: 'উপকারী পড়াশোনা / ইলম', target: '২০ মিনিট' },
        h_speech: { name: 'জবান ও দৃষ্টি সংযত রাখা', target: 'সচেতন থাকা' }
      }
    }
  };

  function getLang() {
    return state?.settings?.lang === 'bn' ? 'bn' : 'en';
  }

  function t(key) {
    const lang = getLang();
    return I18N[lang][key] ?? I18N.en[key] ?? key;
  }

  // Application State
  let state = loadState();
  let selectedDate = getTodayISO();
  let lastKnownToday = selectedDate;
  let activeExcelSheet = 'Salah_Log';
  let activeHabitFilter = 'All';
  let heatmapDays = 14;
  let excelSortCol = null;
  let excelSortDir = 'desc';
  let excelPage = 1;
  let excelShowAll = false;
  let promptIndex = 0;
  let deferredInstallPrompt = null;
  let lastClearSnapshot = null;
  let linkedFileHandle = null;
  let linkedFileHandleName = '';
  let needsReconnectHandle = false;
  let editingHabitId = null;
  let pendingSync = false;
  let syncDebounceTimer = null;
  let toastTimer = null;

  // DOM Elements
  const el = {
    datePicker: document.getElementById('datePicker'),
    hijriDate: document.getElementById('hijriDate'),
    btnPrevDay: document.getElementById('btnPrevDay'),
    btnNextDay: document.getElementById('btnNextDay'),
    btnToday: document.getElementById('btnToday'),
    relativeDateBadge: document.getElementById('relativeDateBadge'),

    salahList: document.getElementById('salahList'),
    salahDayBadge: document.getElementById('salahDayBadge'),
    salahBreakdownPill: document.getElementById('salahBreakdownPill'),
    btnMarkAllOnTime: document.getElementById('btnMarkAllOnTime'),
    btnMarkRemainingJamaah: document.getElementById('btnMarkRemainingJamaah'),
    btnClearSalahDay: document.getElementById('btnClearSalahDay'),
    btnPrintToday: document.getElementById('btnPrintToday'),
    chkSunnah: document.getElementById('chkSunnah'),
    chkWitr: document.getElementById('chkWitr'),
    chkTahajjud: document.getElementById('chkTahajjud'),
    chkDuha: document.getElementById('chkDuha'),
    salahNotes: document.getElementById('salahNotes'),
    salahNotesCount: document.getElementById('salahNotesCount'),

    habitList: document.getElementById('habitList'),
    habitFilterPills: document.getElementById('habitFilterPills'),
    archivedHabitsWrap: document.getElementById('archivedHabitsWrap'),
    btnToggleArchived: document.getElementById('btnToggleArchived'),
    archivedHabitsList: document.getElementById('archivedHabitsList'),
    btnCopyYesterdayHabits: document.getElementById('btnCopyYesterdayHabits'),
    btnCheckAllHabits: document.getElementById('btnCheckAllHabits'),
    btnOpenAddHabit: document.getElementById('btnOpenAddHabit'),
    addHabitForm: document.getElementById('addHabitForm'),
    btnSubmitHabit: document.getElementById('btnSubmitHabit'),
    btnCancelAddHabit: document.getElementById('btnCancelAddHabit'),
    newHabitName: document.getElementById('newHabitName'),
    newHabitCategory: document.getElementById('newHabitCategory'),
    newHabitTarget: document.getElementById('newHabitTarget'),
    targetPresetChips: document.getElementById('targetPresetChips'),

    moodSelector: document.getElementById('moodSelector'),
    journalPromptText: document.getElementById('journalPromptText'),
    btnNextPrompt: document.getElementById('btnNextPrompt'),
    journalGratitude: document.getElementById('journalGratitude'),
    journalReflection: document.getElementById('journalReflection'),
    journalDua: document.getElementById('journalDua'),
    gratitudeCount: document.getElementById('gratitudeCount'),
    reflectionCount: document.getElementById('reflectionCount'),
    duaCount: document.getElementById('duaCount'),

    todaySalahScore: document.getElementById('todaySalahScore'),
    todayHabitsScore: document.getElementById('todayHabitsScore'),
    todaySalahBar: document.getElementById('todaySalahBar'),
    todayHabitsBar: document.getElementById('todayHabitsBar'),
    currentStreakVal: document.getElementById('currentStreakVal'),
    lastSyncVal: document.getElementById('lastSyncVal'),

    excelStatusDot: document.getElementById('excelStatusDot'),
    excelStatusText: document.getElementById('excelStatusText'),
    btnLinkExcel: document.getElementById('btnLinkExcel'),
    btnOpenExcel: document.getElementById('btnOpenExcel'),
    btnReconnectExcel: document.getElementById('btnReconnectExcel'),
    btnExportExcel: document.getElementById('btnExportExcel'),
    inputImportExcel: document.getElementById('inputImportExcel'),
    chkAutoDownload: document.getElementById('chkAutoDownload'),
    syncBanner: document.getElementById('syncBanner'),
    btnDismissBanner: document.getElementById('btnDismissBanner'),
    fsApiFallbackNote: document.getElementById('fsApiFallbackNote'),

    btnThemeToggle: document.getElementById('btnThemeToggle'),
    btnLangToggle: document.getElementById('btnLangToggle'),
    btnInstallApp: document.getElementById('btnInstallApp'),
    btnShortcutsHelp: document.getElementById('btnShortcutsHelp'),
    swUpdateBanner: document.getElementById('swUpdateBanner'),
    btnReloadUpdate: document.getElementById('btnReloadUpdate'),
    backupReminderBanner: document.getElementById('backupReminderBanner'),
    backupReminderText: document.getElementById('backupReminderText'),
    btnQuickBackupXlsx: document.getElementById('btnQuickBackupXlsx'),
    btnDismissBackupReminder: document.getElementById('btnDismissBackupReminder'),
    iconSun: document.getElementById('iconSun'),
    iconMoon: document.getElementById('iconMoon'),

    kpiTotalDays: document.getElementById('kpiTotalDays'),
    kpiOnTimeRate: document.getElementById('kpiOnTimeRate'),
    kpiJamaahRate: document.getElementById('kpiJamaahRate'),
    kpiBestStreak: document.getElementById('kpiBestStreak'),
    heatmapRange: document.getElementById('heatmapRange'),
    btnPrintAnalytics: document.getElementById('btnPrintAnalytics'),
    salahHeatmap: document.getElementById('salahHeatmap'),
    prayerBreakdownList: document.getElementById('prayerBreakdownList'),
    weeklyComparisonGrid: document.getElementById('weeklyComparisonGrid'),
    analyticsCallout: document.getElementById('analyticsCallout'),
    scoreTrendChart: document.getElementById('scoreTrendChart'),
    naflSummaryGrid: document.getElementById('naflSummaryGrid'),
    moodDistributionList: document.getElementById('moodDistributionList'),
    habitAnalyticsList: document.getElementById('habitAnalyticsList'),

    sheetTabs: document.getElementById('sheetTabs'),
    excelSearchInput: document.getElementById('excelSearchInput'),
    importModeSelect: document.getElementById('importModeSelect'),
    excelRowCount: document.getElementById('excelRowCount'),
    btnExportCsv: document.getElementById('btnExportCsv'),
    excelPreviewTable: document.getElementById('excelPreviewTable'),
    excelPagination: document.getElementById('excelPagination'),
    btnPrevPage: document.getElementById('btnPrevPage'),
    btnNextPage: document.getElementById('btnNextPage'),
    btnShowAllRows: document.getElementById('btnShowAllRows'),
    excelPageInfo: document.getElementById('excelPageInfo'),
    storageStats: document.getElementById('storageStats'),
    storageQuotaText: document.getElementById('storageQuotaText'),
    networkStatusPill: document.getElementById('networkStatusPill'),
    btnBackupJson: document.getElementById('btnBackupJson'),
    inputRestoreJson: document.getElementById('inputRestoreJson'),
    btnResetData: document.getElementById('btnResetData'),
    shortcutsModal: document.getElementById('shortcutsModal'),
    btnCloseShortcuts: document.getElementById('btnCloseShortcuts'),
    shortcutsList: document.getElementById('shortcutsList'),
    toast: document.getElementById('toast'),
    toastMsg: document.getElementById('toastMsg'),
    toastUndoBtn: document.getElementById('toastUndoBtn')
  };

  // --- Initialization ---
  async function init() {
    registerServiceWorker();
    applyTheme(state.settings.theme || 'light');
    applyLanguage(getLang());
    el.chkAutoDownload.checked = Boolean(state.settings.autoDownload);
    if (state.settings.bannerDismissed) {
      el.syncBanner.classList.add('hidden');
    }

    if (!supportsFileSystemAccess()) {
      el.fsApiFallbackNote.classList.remove('hidden');
      el.btnLinkExcel.textContent = t('exportXlsx');
      el.btnLinkExcel.title = 'Direct file linking requires Chrome/Edge on localhost or HTTPS. Click to export .xlsx.';
    } else {
      el.btnOpenExcel.classList.remove('hidden');
      await checkSavedFileHandle();
    }

    el.datePicker.max = getTodayISO();
    el.datePicker.value = selectedDate;
    updateNetworkStatus();
    bindEvents();
    renderAll();
  }

  function isValidISODate(str) {
    return typeof str === 'string' && /^\d{4}-\d{2}-\d{2}$/.test(str);
  }

  function normalizeHabits(list) {
    if (!Array.isArray(list) || !list.length) return DEFAULT_HABITS.map(h => ({ ...h }));
    return list
      .filter(h => h && typeof h === 'object' && String(h.name || '').trim())
      .map((h, idx) => ({
        id: String(h.id || `h_norm_${idx}`),
        name: String(h.name).trim(),
        category: CAT_KEY_MAP[h.category] ? h.category : 'Spiritual',
        target: String(h.target || 'Daily').trim(),
        archived: Boolean(h.archived),
        customized: Boolean(h.customized)
      }));
  }

  function normalizeDays(daysObj) {
    if (!daysObj || typeof daysObj !== 'object') return {};
    const out = {};
    Object.keys(daysObj).forEach(k => {
      if (!isValidISODate(k)) return;
      const d = daysObj[k];
      if (!d || typeof d !== 'object') return;
      const empty = createEmptyDay();
      const s = d.salah || {};
      PRAYERS.forEach(p => {
        if (VALID_SALAH_STATUSES.has(s[p.key])) empty.salah[p.key] = s[p.key];
      });
      empty.salah.sunnah = Boolean(s.sunnah);
      empty.salah.witr = Boolean(s.witr);
      empty.salah.tahajjud = Boolean(s.tahajjud);
      empty.salah.duha = Boolean(s.duha);
      empty.salah.notes = typeof s.notes === 'string' ? s.notes : '';
      if (d.habits && typeof d.habits === 'object') empty.habits = d.habits;
      if (d.journal && typeof d.journal === 'object') {
        empty.journal = {
          mood: typeof d.journal.mood === 'string' ? d.journal.mood : '',
          gratitude: typeof d.journal.gratitude === 'string' ? d.journal.gratitude : '',
          reflection: typeof d.journal.reflection === 'string' ? d.journal.reflection : '',
          dua: typeof d.journal.dua === 'string' ? d.journal.dua : ''
        };
      }
      out[k] = empty;
    });
    return out;
  }

  function loadState() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (raw) {
        const parsed = JSON.parse(raw);
        return {
          habits: normalizeHabits(parsed.habits),
          days: normalizeDays(parsed.days),
          settings: parsed.settings || { theme: 'light', autoDownload: false, bannerDismissed: false },
          lastSyncedAt: parsed.lastSyncedAt || null
        };
      }
    } catch (e) {
      console.warn('Could not load saved state:', e);
    }
    return {
      habits: DEFAULT_HABITS.map(h => ({ ...h })),
      days: {},
      settings: { theme: 'light', autoDownload: false, bannerDismissed: false },
      lastSyncedAt: null
    };
  }

  function saveStateLocal() {
    pruneEmptyDays();
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify(state));
    } catch (e) {
      console.error('Failed to save to localStorage:', e);
      showToast(t('toastQuotaExceeded'));
    }
  }

  function createEmptyDay() {
    return {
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

  function isDayEmpty(day) {
    if (!day) return true;
    const s = day.salah || {};
    const anyPrayer = PRAYERS.some(p => s[p.key] && s[p.key] !== 'Not Logged');
    const anyNafl = Boolean(s.sunnah || s.witr || s.tahajjud || s.duha || (s.notes && s.notes.trim()));
    const habits = day.habits || {};
    const anyHabit = Object.values(habits).some(h => h && (h.completed || (h.value && String(h.value).trim())));
    const j = day.journal || {};
    const anyJournal = Boolean(j.mood || (j.gratitude && j.gratitude.trim()) || (j.reflection && j.reflection.trim()) || (j.dua && j.dua.trim()));
    return !(anyPrayer || anyNafl || anyHabit || anyJournal);
  }

  function pruneEmptyDays() {
    Object.keys(state.days).forEach(d => {
      if (isDayEmpty(state.days[d])) {
        delete state.days[d];
      }
    });
  }

  function peekDayRecord(dateStr) {
    return state.days[dateStr] || createEmptyDay();
  }

  function getDayRecord(dateStr) {
    if (!state.days[dateStr]) {
      state.days[dateStr] = createEmptyDay();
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

  function formatHijriParts(hy, hm, hd) {
    const enMonths = ['Muharram', 'Safar', 'Rabi al-Awwal', 'Rabi al-Thani', 'Jumada al-Awwal', 'Jumada al-Akhirah', 'Rajab', 'Shaban', 'Ramadan', 'Shawwal', 'Dhul Qadah', 'Dhul Hijjah'];
    const bnMonths = ['মুহাররম', 'সফর', 'রবিউল আউয়াল', 'রবিউস সানি', 'জুমাদাল উলা', 'জুমাদাল আখিরাহ', 'রজব', 'শাবান', 'রমজান', 'শাওয়াল', 'জিলকদ', 'জিলহজ'];
    if (getLang() === 'bn') {
      const toBnDigits = (num) => String(num).replace(/\d/g, ch => '০১২৩৪৫৬৭৮৯'[ch]);
      return `${toBnDigits(hd)} ${bnMonths[hm - 1] || ''} ${toBnDigits(hy)} হিজরি`;
    }
    return `${hd} ${enMonths[hm - 1] || ''} ${hy} AH`;
  }

  function gregorianToHijriFallback(y, m, d) {
    const jd = Math.floor((1461 * (y + 4800 + Math.floor((m - 14) / 12))) / 4)
      + Math.floor((367 * (m - 2 - 12 * Math.floor((m - 14) / 12))) / 12)
      - Math.floor((3 * Math.floor((y + 4900 + Math.floor((m - 14) / 12)) / 100)) / 4)
      + d - 32075;
    let l = jd - 1948440 + 10632;
    const n = Math.floor((l - 1) / 10631);
    l = l - 10631 * n + 354;
    const j = (Math.floor((10985 - l) / 5316)) * (Math.floor((50 * l) / 17719))
      + (Math.floor(l / 5670)) * (Math.floor((43 * l) / 15238));
    l = l - (Math.floor((30 - j) / 15)) * (Math.floor((17719 * j) / 50))
      - (Math.floor(j / 16)) * (Math.floor((15238 * j) / 43)) + 29;
    const hm = Math.floor((24 * l) / 709);
    const hd = l - Math.floor((709 * hm) / 24);
    const hy = 30 * n + j - 30;
    return formatHijriParts(hy, hm, hd);
  }

  function formatHijri(dateStr) {
    if (!isValidISODate(dateStr)) return '';
    const [y, m, d] = dateStr.split('-').map(Number);
    const dt = new Date(y, m - 1, d, 12, 0, 0);
    const candidates = ['en-u-ca-islamic-umalqura', 'en-TN-u-ca-islamic-umalqura', 'en-u-ca-islamic'];
    for (const loc of candidates) {
      try {
        const fmt = new Intl.DateTimeFormat(loc, {
          day: 'numeric',
          month: 'numeric',
          year: 'numeric'
        });
        const cal = fmt.resolvedOptions()?.calendar || '';
        if (!cal.startsWith('islamic')) continue;
        const parts = fmt.formatToParts(dt);
        const hy = parseInt(parts.find(p => p.type === 'year')?.value || '', 10);
        const hm = parseInt(parts.find(p => p.type === 'month')?.value || '', 10);
        const hd = parseInt(parts.find(p => p.type === 'day')?.value || '', 10);
        if (hy >= 1300 && hy <= 1600 && hm >= 1 && hm <= 12 && hd >= 1 && hd <= 30) {
          return formatHijriParts(hy, hm, hd);
        }
      } catch {
        // try next locale
      }
    }
    return gregorianToHijriFallback(y, m, d);
  }

  // --- Event Bindings ---
  function bindEvents() {
    // Tabs
    document.querySelectorAll('.tab').forEach(btn => {
      btn.addEventListener('click', () => {
        flushPendingSync();
        closeHabitForm();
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
      flushPendingSync();
      closeHabitForm();
      if (!e.target.value) {
        el.datePicker.value = selectedDate;
        return;
      }
      const today = getTodayISO();
      selectedDate = e.target.value > today ? today : e.target.value;
      el.datePicker.value = selectedDate;
      renderAll();
    });
    el.btnPrevDay.addEventListener('click', () => {
      flushPendingSync();
      closeHabitForm();
      selectedDate = shiftDate(selectedDate, -1);
      el.datePicker.value = selectedDate;
      renderAll();
    });
    el.btnNextDay.addEventListener('click', () => {
      const today = getTodayISO();
      if (selectedDate >= today) return;
      flushPendingSync();
      closeHabitForm();
      const next = shiftDate(selectedDate, 1);
      selectedDate = next > today ? today : next;
      el.datePicker.value = selectedDate;
      renderAll();
    });
    el.btnToday.addEventListener('click', () => {
      flushPendingSync();
      closeHabitForm();
      selectedDate = getTodayISO();
      el.datePicker.value = selectedDate;
      renderAll();
    });

    // Quick Salah Day Actions
    el.btnMarkAllOnTime.addEventListener('click', () => {
      const day = getDayRecord(selectedDate);
      PRAYERS.forEach(p => {
        if (!day.salah[p.key] || day.salah[p.key] === 'Not Logged') {
          day.salah[p.key] = 'On Time';
        }
      });
      renderSalah();
      commitEntry();
      showToast(t('toastMarkedAllOnTime'));
    });

    el.btnMarkRemainingJamaah.addEventListener('click', () => {
      const day = getDayRecord(selectedDate);
      PRAYERS.forEach(p => {
        if (!day.salah[p.key] || day.salah[p.key] === 'Not Logged') {
          day.salah[p.key] = 'Jamaah';
        }
      });
      renderSalah();
      commitEntry();
      showToast(t('toastMarkedJamaah'));
    });

    el.btnClearSalahDay.addEventListener('click', () => {
      const day = getDayRecord(selectedDate);
      const snapshotDate = selectedDate;
      lastClearSnapshot = JSON.parse(JSON.stringify(day.salah));
      PRAYERS.forEach(p => { day.salah[p.key] = 'Not Logged'; });
      day.salah.sunnah = false;
      day.salah.witr = false;
      day.salah.tahajjud = false;
      day.salah.duha = false;
      day.salah.notes = '';
      renderSalah();
      commitEntry();
      showToast(t('toastClearedSalah'), () => {
        if (!lastClearSnapshot) return;
        const targetDay = getDayRecord(snapshotDate);
        targetDay.salah = lastClearSnapshot;
        lastClearSnapshot = null;
        renderSalah();
        commitEntry();
      });
    });

    el.btnPrintToday.addEventListener('click', () => window.print());
    el.btnPrintAnalytics.addEventListener('click', () => window.print());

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
      el.salahNotesCount.textContent = `${el.salahNotes.value.length}/200`;
      commitEntryDebounced();
    });

    // Quick Habit Actions & Target Presets
    el.btnCopyYesterdayHabits.addEventListener('click', () => {
      const yest = shiftDate(selectedDate, -1);
      const yDay = state.days[yest];
      const yHabits = yDay?.habits || {};
      const keys = Object.keys(yHabits).filter(id => yHabits[id]?.completed);
      if (keys.length === 0) {
        showToast(t('toastNothingYesterday'));
        return;
      }
      const day = getDayRecord(selectedDate);
      keys.forEach(id => {
        const cur = day.habits[id] || { completed: false, value: '' };
        day.habits[id] = { ...cur, completed: true };
      });
      renderHabits();
      commitEntry();
      showToast(t('toastCopiedYesterday'));
    });

    el.btnCheckAllHabits.addEventListener('click', () => {
      const active = getActiveHabits().filter(h => activeHabitFilter === 'All' || h.category === activeHabitFilter);
      if (!active.length) return;
      const day = getDayRecord(selectedDate);
      active.forEach(h => {
        const cur = day.habits[h.id] || { completed: false, value: '' };
        day.habits[h.id] = { ...cur, completed: true };
      });
      renderHabits();
      commitEntry();
      showToast(t('toastCheckedAllHabits'));
    });

    el.targetPresetChips.querySelectorAll('.preset-chip').forEach(chip => {
      chip.addEventListener('click', () => {
        el.newHabitTarget.value = chip.dataset.preset;
        el.newHabitTarget.focus();
      });
    });

    // Add / Edit Habit
    el.btnOpenAddHabit.addEventListener('click', () => {
      const wasOpen = !el.addHabitForm.classList.contains('hidden');
      const wasEditing = Boolean(editingHabitId);
      editingHabitId = null;
      el.addHabitForm.reset();
      el.btnSubmitHabit.textContent = t('btnSaveHabit');
      if (wasOpen && !wasEditing) {
        el.addHabitForm.classList.add('hidden');
      } else {
        el.addHabitForm.classList.remove('hidden');
        el.newHabitName.focus();
      }
    });
    el.btnCancelAddHabit.addEventListener('click', closeHabitForm);
    el.addHabitForm.addEventListener('submit', (e) => {
      e.preventDefault();
      const name = el.newHabitName.value.trim();
      if (!name) return;
      const category = el.newHabitCategory.value;
      const target = el.newHabitTarget.value.trim() || 'Daily';

      if (editingHabitId) {
        const existing = state.habits.find(h => h.id === editingHabitId);
        if (existing) {
          existing.name = name;
          existing.category = category;
          existing.target = target;
          existing.customized = true;
        }
        closeHabitForm();
        commitEntry();
        renderHabits();
        showToast(t('toastUpdatedHabit').replace('{name}', name));
        return;
      }

      const newHabit = {
        id: 'h_' + Date.now(),
        name,
        category,
        target,
        customized: true
      };
      state.habits.push(newHabit);
      closeHabitForm();
      commitEntry();
      renderHabits();
      showToast(t('toastAddedHabit').replace('{name}', name));
    });

    // Habit Category Filter & Archived Toggle
    el.habitFilterPills.querySelectorAll('.filter-pill').forEach(btn => {
      btn.addEventListener('click', () => {
        activeHabitFilter = btn.dataset.cat;
        el.habitFilterPills.querySelectorAll('.filter-pill').forEach(b => {
          b.classList.toggle('active', b === btn);
        });
        renderHabits();
      });
    });

    el.btnToggleArchived.addEventListener('click', () => {
      el.archivedHabitsList.classList.toggle('hidden');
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

    const bindJournalInput = (inputEl, countEl, field) => {
      inputEl.addEventListener('input', () => {
        const day = getDayRecord(selectedDate);
        day.journal[field] = inputEl.value;
        if (countEl) countEl.textContent = `${inputEl.value.length}/500`;
        commitEntryDebounced();
      });
    };
    bindJournalInput(el.journalGratitude, el.gratitudeCount, 'gratitude');
    bindJournalInput(el.journalReflection, el.reflectionCount, 'reflection');
    bindJournalInput(el.journalDua, el.duaCount, 'dua');

    el.btnNextPrompt.addEventListener('click', () => {
      promptIndex = (promptIndex + 1) % 3;
      renderJournalPrompt();
    });

    // Excel Controls
    el.btnLinkExcel.addEventListener('click', handleLinkOrExportClick);
    el.btnOpenExcel.addEventListener('click', handleOpenExistingExcel);
    el.btnReconnectExcel.addEventListener('click', reconnectSavedHandle);
    el.btnExportExcel.addEventListener('click', () => downloadWorkbook(true));
    el.inputImportExcel.addEventListener('change', handleImportExcel);

    el.chkAutoDownload.addEventListener('change', () => {
      state.settings.autoDownload = el.chkAutoDownload.checked;
      saveStateLocal();
      showToast(t(state.settings.autoDownload ? 'toastAutoDlOn' : 'toastAutoDlOff'));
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

    // Language (English / বাংলা)
    el.btnLangToggle.addEventListener('click', () => {
      const next = getLang() === 'en' ? 'bn' : 'en';
      state.settings.lang = next;
      saveStateLocal();
      applyLanguage(next);
      renderAll();
      updateExcelStatusUI(Boolean(linkedFileHandle), linkedFileHandleName, needsReconnectHandle);
    });

    // Lifecycle: flush pending sync, midnight rollover, online/offline, keyboard shortcuts
    document.addEventListener('visibilitychange', () => {
      if (document.visibilityState === 'hidden') {
        flushPendingSync();
      } else {
        checkMidnightRollover();
      }
    });
    window.addEventListener('focus', checkMidnightRollover);
    window.addEventListener('beforeunload', flushPendingSync);
    window.addEventListener('online', updateNetworkStatus);
    window.addEventListener('offline', updateNetworkStatus);

    document.addEventListener('keydown', (e) => {
      if (e.key === 'Escape') {
        if (!el.shortcutsModal.classList.contains('hidden')) {
          el.shortcutsModal.classList.add('hidden');
          return;
        }
        if (!el.addHabitForm.classList.contains('hidden')) {
          closeHabitForm();
          return;
        }
      }
      const activeTag = document.activeElement?.tagName;
      if (activeTag === 'INPUT' || activeTag === 'TEXTAREA' || activeTag === 'SELECT') return;
      if (!e.altKey) return;
      if (e.key === 'ArrowLeft') {
        e.preventDefault();
        el.btnPrevDay.click();
      } else if (e.key === 'ArrowRight') {
        e.preventDefault();
        el.btnNextDay.click();
      } else if (e.key.toLowerCase() === 't') {
        e.preventDefault();
        el.btnToday.click();
      }
    });

    // Shortcuts Modal, PWA Install & Backup Reminder
    el.btnShortcutsHelp.addEventListener('click', () => {
      renderShortcutsModal();
      el.shortcutsModal.classList.remove('hidden');
    });
    el.btnCloseShortcuts.addEventListener('click', () => el.shortcutsModal.classList.add('hidden'));
    el.shortcutsModal.addEventListener('click', (e) => {
      if (e.target === el.shortcutsModal) el.shortcutsModal.classList.add('hidden');
    });

    window.addEventListener('beforeinstallprompt', (e) => {
      e.preventDefault();
      deferredInstallPrompt = e;
      el.btnInstallApp.classList.remove('hidden');
    });
    el.btnInstallApp.addEventListener('click', async () => {
      if (!deferredInstallPrompt) return;
      deferredInstallPrompt.prompt();
      await deferredInstallPrompt.userChoice;
      deferredInstallPrompt = null;
      el.btnInstallApp.classList.add('hidden');
    });

    el.btnQuickBackupXlsx.addEventListener('click', () => {
      downloadWorkbook(true);
      el.backupReminderBanner.classList.add('hidden');
    });
    el.btnDismissBackupReminder.addEventListener('click', () => {
      state.settings.backupReminderDismissedAt = Date.now();
      saveStateLocal();
      el.backupReminderBanner.classList.add('hidden');
    });

    // Analytics Heatmap Range
    el.heatmapRange.querySelectorAll('button').forEach(btn => {
      btn.addEventListener('click', () => {
        heatmapDays = Number(btn.dataset.days) || 14;
        el.heatmapRange.querySelectorAll('button').forEach(b => {
          b.classList.toggle('btn-primary', b === btn);
          b.classList.toggle('btn-outline', b !== btn);
        });
        renderAnalytics();
      });
    });

    // Excel Preview Search, Pagination & CSV Export
    el.excelSearchInput.addEventListener('input', () => {
      excelPage = 1;
      renderExcelPreview();
    });
    el.btnPrevPage.addEventListener('click', () => {
      if (excelPage > 1) {
        excelPage--;
        renderExcelPreview();
      }
    });
    el.btnNextPage.addEventListener('click', () => {
      excelPage++;
      renderExcelPreview();
    });
    el.btnShowAllRows.addEventListener('click', () => {
      excelShowAll = !excelShowAll;
      excelPage = 1;
      renderExcelPreview();
    });
    el.btnExportCsv.addEventListener('click', exportActiveSheetCsv);

    // Data Backup / Restore / Reset
    el.btnBackupJson.addEventListener('click', handleBackupJson);
    el.inputRestoreJson.addEventListener('change', handleRestoreJson);
    el.btnResetData.addEventListener('click', handleResetData);

    // Excel Preview Sheet Tabs
    el.sheetTabs.querySelectorAll('button').forEach(btn => {
      btn.addEventListener('click', () => {
        activeExcelSheet = btn.dataset.sheet;
        excelSortCol = null;
        excelPage = 1;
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

  function applyLanguage(lang) {
    document.documentElement.setAttribute('lang', lang);
    document.title = lang === 'bn' ? 'Master Cottage সালাহ ট্র্যাকার' : 'Master Cottage Salah Tracker';
    el.btnLangToggle.textContent = lang === 'bn' ? 'বাংলা / EN' : 'EN / বাংলা';

    document.querySelectorAll('[data-i18n]').forEach(node => {
      const key = node.dataset.i18n;
      const val = I18N[lang][key];
      if (val !== undefined) {
        if (val.includes('<')) node.innerHTML = val;
        else node.textContent = val;
      }
    });

    document.querySelectorAll('[data-i18n-placeholder]').forEach(node => {
      const key = node.dataset.i18nPlaceholder;
      const val = I18N[lang][key];
      if (val !== undefined) node.setAttribute('placeholder', val);
    });

    if (!supportsFileSystemAccess()) {
      el.btnLinkExcel.textContent = t('exportXlsx');
    } else if (!linkedFileHandle) {
      el.btnLinkExcel.textContent = t('linkExcelFile');
    }
    el.btnReconnectExcel.textContent = t('reconnect');
    el.btnOpenExcel.textContent = t('openExcel');
    el.btnSubmitHabit.textContent = editingHabitId ? t('btnUpdateHabit') : t('btnSaveHabit');
    el.hijriDate.title = t('hijriTitle');
    el.btnDismissBanner.setAttribute('aria-label', t('dismissBanner'));
    el.btnPrevDay.title = t('prevDayTitle');
    el.btnNextDay.title = t('nextDayTitle');
    el.btnExportExcel.title = t('exportXlsxTitle');
    el.btnThemeToggle.title = t('themeToggleTitle');
    el.btnLangToggle.title = t('langToggleTitle');
    el.btnShortcutsHelp.title = t('shortcutsHelpTitle');
    const importLabel = document.querySelector('label[for="inputImportExcel"]');
    if (importLabel) importLabel.title = t('importXlsxTitle');
    const autoDlLabel = el.chkAutoDownload.closest('label');
    if (autoDlLabel) autoDlLabel.title = t('autoDlTitle');
    renderJournalPrompt();
    if (!el.shortcutsModal.classList.contains('hidden')) renderShortcutsModal();
    updateNetworkStatus();
  }

  function renderJournalPrompt() {
    const prompts = I18N[getLang()].journalPrompts || I18N.en.journalPrompts;
    el.journalPromptText.textContent = prompts[promptIndex % prompts.length] || '';
  }

  function renderShortcutsModal() {
    const items = getLang() === 'bn'
      ? [
          ['Alt + ←', 'আগের দিনে যান'],
          ['Alt + →', 'পরের দিনে যান'],
          ['Alt + T', 'আজকের তারিখে ফিরে আসুন'],
          ['Esc', 'ফর্ম বা মডাল বন্ধ করুন']
        ]
      : [
          ['Alt + ←', 'Go to previous day'],
          ['Alt + →', 'Go to next day'],
          ['Alt + T', 'Jump to Today'],
          ['Esc', 'Close habit form or modal']
        ];
    el.shortcutsList.innerHTML = items
      .map(([k, desc]) => `<div class="shortcut-row"><span>${escapeHtml(desc)}</span><kbd>${escapeHtml(k)}</kbd></div>`)
      .join('');
  }

  function closeHabitForm() {
    editingHabitId = null;
    el.addHabitForm.classList.add('hidden');
    el.addHabitForm.reset();
    el.btnSubmitHabit.textContent = t('btnSaveHabit');
  }

  function updateNetworkStatus() {
    const isOnline = navigator.onLine !== false;
    el.networkStatusPill.textContent = isOnline ? t('onlineLabel') : t('offlineLabel');
    el.networkStatusPill.classList.toggle('offline', !isOnline);
  }

  function renderStorageStats() {
    const dayCount = Object.keys(state.days).filter(isValidISODate).length;
    const habitCount = getActiveHabits().length;
    el.storageStats.textContent = t('storageStatsText')
      .replace('{days}', dayCount)
      .replace('{habits}', habitCount);

    const rawBytes = (localStorage.getItem(STORAGE_KEY) || '').length * 2;
    const kb = Math.max(1, Math.round(rawBytes / 1024));
    el.storageQuotaText.textContent = t('kbUsed').replace('{kb}', kb);

    const sevenDaysMs = 7 * 24 * 60 * 60 * 1000;
    const lastSyncMs = state.lastSyncedAt ? new Date(state.lastSyncedAt).getTime() : 0;
    const dismissedAt = state.settings.backupReminderDismissedAt || 0;
    const needsReminder = dayCount >= 7 && (Date.now() - lastSyncMs > sevenDaysMs) && (Date.now() - dismissedAt > sevenDaysMs);
    el.backupReminderBanner.classList.toggle('hidden', !needsReminder);
    if (needsReminder) {
      el.backupReminderText.textContent = t('backupReminderText').replace('{days}', dayCount);
    }
  }

  // --- Commit & Auto-Sync to Excel ---
  function commitEntry() {
    saveStateLocal();
    renderSummaryStrip();
    syncToExcelIfConfigured();
  }

  function commitEntryDebounced() {
    pendingSync = true;
    saveStateLocal();
    el.lastSyncVal.textContent = t('savingLabel');
    clearTimeout(syncDebounceTimer);
    syncDebounceTimer = setTimeout(() => {
      pendingSync = false;
      renderSummaryStrip();
      syncToExcelIfConfigured();
    }, 600);
  }

  function flushPendingSync() {
    if (!pendingSync) return;
    clearTimeout(syncDebounceTimer);
    pendingSync = false;
    saveStateLocal();
    renderSummaryStrip();
    syncToExcelIfConfigured();
  }

  function checkMidnightRollover() {
    const newToday = getTodayISO();
    if (newToday !== lastKnownToday) {
      const wasOnYesterday = selectedDate === lastKnownToday;
      lastKnownToday = newToday;
      el.datePicker.max = newToday;
      if (wasOnYesterday) {
        selectedDate = newToday;
        el.datePicker.value = selectedDate;
      }
      renderAll();
    }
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

  function getRelativeDateLabel(dateStr) {
    const today = getTodayISO();
    if (dateStr === today) return t('relToday');
    if (dateStr === shiftDate(today, -1)) return t('relYesterday');
    const [y, m, d] = dateStr.split('-').map(Number);
    const dt = new Date(y, m - 1, d);
    return dt.toLocaleDateString(getLang() === 'bn' ? 'bn-BD' : 'en-US', { weekday: 'short' });
  }

  // --- Rendering ---
  function renderAll() {
    const today = getTodayISO();
    el.datePicker.max = today;
    el.btnNextDay.disabled = selectedDate >= today;
    el.relativeDateBadge.textContent = getRelativeDateLabel(selectedDate);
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
    const day = peekDayRecord(selectedDate);
    el.salahList.innerHTML = '';

    PRAYERS.forEach(p => {
      const currentStatus = day.salah[p.key] || 'Not Logged';
      const row = document.createElement('div');
      row.className = 'salah-row';

      const nameGroup = document.createElement('div');
      nameGroup.className = 'salah-name-group';
      const prayerLabel = I18N[getLang()].prayers[p.key] || p.key;
      nameGroup.innerHTML = `<span class="salah-name">${prayerLabel}</span><span class="salah-arabic">${p.arabic}</span>`;

      const pills = document.createElement('div');
      pills.className = 'salah-status-pills';

      const statusKeyMap = {
        'Jamaah': 'statusJamaah',
        'On Time': 'statusOnTime',
        'Qada': 'statusQada',
        'Missed': 'statusMissed'
      };

      PRAYER_STATUSES.forEach(status => {
        const btn = document.createElement('button');
        btn.type = 'button';
        const isActive = currentStatus === status;
        btn.className = 'status-btn' + (isActive ? ' active' : '');
        btn.dataset.status = status;
        btn.setAttribute('aria-pressed', isActive ? 'true' : 'false');
        btn.textContent = t(statusKeyMap[status]);
        btn.addEventListener('click', () => {
          const writeDay = getDayRecord(selectedDate);
          writeDay.salah[p.key] = currentStatus === status ? 'Not Logged' : status;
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
    el.salahNotesCount.textContent = `${(day.salah.notes || '').length}/200`;

    const jCount = PRAYERS.filter(p => day.salah[p.key] === 'Jamaah').length;
    const tCount = PRAYERS.filter(p => day.salah[p.key] === 'On Time').length;
    const qCount = PRAYERS.filter(p => day.salah[p.key] === 'Qada').length;
    el.salahBreakdownPill.textContent = `J:${jCount} • T:${tCount} • Q:${qCount}`;

    const completedCount = countSalahCompleted(day.salah);
    el.salahDayBadge.textContent = `${Math.round((completedCount / 5) * 100)}%`;
  }

  function getActiveHabits() {
    return state.habits.filter(h => !h.archived);
  }

  function getHabitDisplayInfo(habit) {
    const defHabit = !habit.customized ? I18N[getLang()].defaultHabits[habit.id] : null;
    return {
      name: defHabit ? defHabit.name : habit.name,
      target: defHabit ? defHabit.target : habit.target,
      cat: CAT_KEY_MAP[habit.category] ? t(CAT_KEY_MAP[habit.category]) : habit.category
    };
  }

  function getHabitStreak(habitId) {
    const today = getTodayISO();
    let streak = 0;
    let checkDate = state.days[today]?.habits?.[habitId]?.completed ? today : shiftDate(today, -1);
    while (state.days[checkDate]?.habits?.[habitId]?.completed) {
      streak++;
      checkDate = shiftDate(checkDate, -1);
    }
    return streak;
  }

  function updateCategoryPillCounts(activeHabits) {
    el.habitFilterPills.querySelectorAll('.filter-pill').forEach(btn => {
      const cat = btn.dataset.cat;
      const baseLabel = cat === 'All' ? t('catAll') : t(CAT_KEY_MAP[cat] || cat);
      const count = cat === 'All' ? activeHabits.length : activeHabits.filter(h => h.category === cat).length;
      btn.textContent = `${baseLabel} (${count})`;
    });
  }

  function renderHabits() {
    const day = peekDayRecord(selectedDate);
    el.habitList.innerHTML = '';

    const activeHabits = getActiveHabits();
    updateCategoryPillCounts(activeHabits);
    const filteredHabits = activeHabitFilter === 'All'
      ? activeHabits
      : activeHabits.filter(h => h.category === activeHabitFilter);

    if (activeHabits.length === 0) {
      el.habitList.innerHTML = `
        <div class="empty-habits">
          <p class="card-desc">${t('noHabits')}</p>
          <button type="button" class="btn btn-outline btn-sm mt-16" id="btnRestoreDefaults">${t('restoreDefaults')}</button>
        </div>
      `;
      document.getElementById('btnRestoreDefaults')?.addEventListener('click', () => {
        DEFAULT_HABITS.forEach(dh => {
          const existing = state.habits.find(h => h.id === dh.id);
          if (existing) {
            existing.archived = false;
          } else {
            state.habits.push({ ...dh });
          }
        });
        commitEntry();
        renderHabits();
        showToast(t('toastRestoredDefaults'));
      });
    } else if (filteredHabits.length === 0) {
      el.habitList.innerHTML = `<p class="card-desc">${t('noHabits')}</p>`;
    }

    const allDates = Object.keys(state.days).filter(isValidISODate);

    filteredHabits.forEach(habit => {
      const entry = day.habits[habit.id] || { completed: false, value: '' };
      const item = document.createElement('div');
      item.className = 'habit-item' + (entry.completed ? ' completed' : '');

      const infoObj = getHabitDisplayInfo(habit);
      const doneTotal = allDates.filter(d => state.days[d]?.habits?.[habit.id]?.completed).length;
      const curStreak = getHabitStreak(habit.id);
      const isDefault = DEFAULT_HABITS.some(dh => dh.id === habit.id) && !habit.customized;
      const hasNote = Boolean(entry.value && String(entry.value).trim());

      const left = document.createElement('div');
      left.className = 'habit-left';

      const cb = document.createElement('input');
      cb.type = 'checkbox';
      cb.className = 'habit-checkbox';
      cb.checked = Boolean(entry.completed);
      cb.addEventListener('change', () => {
        const writeDay = getDayRecord(selectedDate);
        const cur = writeDay.habits[habit.id] || { completed: false, value: '' };
        writeDay.habits[habit.id] = { ...cur, completed: cb.checked };
        renderHabits();
        commitEntry();
      });

      const info = document.createElement('div');
      info.className = 'habit-info';
      info.innerHTML = `
        <span class="habit-title">${escapeHtml(infoObj.name)}</span>
        <div class="habit-meta">
          <span class="cat-badge">${escapeHtml(infoObj.cat)}</span>
          <span class="habit-custom-badge">${isDefault ? t('defaultBadge') : t('customBadge')}</span>
          <span>${t('targetPrefix')} ${escapeHtml(infoObj.target)}</span>
          <span class="habit-streak-badge">${doneTotal}d${curStreak > 0 ? ` • 🔥${curStreak}d` : ''}</span>
          ${hasNote ? `<span class="habit-note-badge">${t('hasNoteBadge')}</span>` : ''}
        </div>
      `;

      left.appendChild(cb);
      left.appendChild(info);

      const right = document.createElement('div');
      right.className = 'habit-right';

      const valInput = document.createElement('input');
      valInput.type = 'text';
      valInput.className = 'habit-val-input';
      valInput.placeholder = t('qtyPlaceholder');
      valInput.value = entry.value || '';
      valInput.addEventListener('input', () => {
        const writeDay = getDayRecord(selectedDate);
        writeDay.habits[habit.id] = { completed: cb.checked, value: valInput.value };
        commitEntryDebounced();
      });

      const editBtn = document.createElement('button');
      editBtn.type = 'button';
      editBtn.className = 'btn-edit-habit';
      editBtn.title = t('editHabitTitle');
      editBtn.innerHTML = '&#9998;';
      editBtn.addEventListener('click', () => {
        editingHabitId = habit.id;
        el.newHabitName.value = habit.name;
        el.newHabitCategory.value = habit.category || 'Spiritual';
        el.newHabitTarget.value = habit.target || '';
        el.btnSubmitHabit.textContent = t('btnUpdateHabit');
        el.addHabitForm.classList.remove('hidden');
        el.newHabitName.focus();
      });

      const delBtn = document.createElement('button');
      delBtn.type = 'button';
      delBtn.className = 'btn-delete-habit';
      delBtn.title = t('removeHabitTitle');
      delBtn.innerHTML = '&times;';
      delBtn.addEventListener('click', () => {
        const msg = t('confirmDeleteHabit').replace('{name}', infoObj.name);
        if (!window.confirm(msg)) return;
        if (editingHabitId === habit.id) {
          closeHabitForm();
        }
        const hasHistory = Object.values(state.days).some(d => d?.habits?.[habit.id]);
        if (hasHistory) {
          habit.archived = true;
        } else {
          state.habits = state.habits.filter(h => h.id !== habit.id);
        }
        renderHabits();
        commitEntry();
        showToast(t('toastRemovedHabit').replace('{name}', infoObj.name));
      });

      const upBtn = document.createElement('button');
      upBtn.type = 'button';
      upBtn.className = 'btn-reorder-habit';
      upBtn.title = t('moveUpTitle');
      upBtn.innerHTML = '&#9650;';
      const fullIdx = state.habits.findIndex(h => h.id === habit.id);
      upBtn.disabled = fullIdx <= 0;
      upBtn.addEventListener('click', () => {
        if (fullIdx <= 0) return;
        [state.habits[fullIdx - 1], state.habits[fullIdx]] = [state.habits[fullIdx], state.habits[fullIdx - 1]];
        renderHabits();
        commitEntry();
      });

      const downBtn = document.createElement('button');
      downBtn.type = 'button';
      downBtn.className = 'btn-reorder-habit';
      downBtn.title = t('moveDownTitle');
      downBtn.innerHTML = '&#9660;';
      downBtn.disabled = fullIdx < 0 || fullIdx >= state.habits.length - 1;
      downBtn.addEventListener('click', () => {
        if (fullIdx < 0 || fullIdx >= state.habits.length - 1) return;
        [state.habits[fullIdx], state.habits[fullIdx + 1]] = [state.habits[fullIdx + 1], state.habits[fullIdx]];
        renderHabits();
        commitEntry();
      });

      right.appendChild(valInput);
      right.appendChild(upBtn);
      right.appendChild(downBtn);
      right.appendChild(editBtn);
      right.appendChild(delBtn);

      item.appendChild(left);
      item.appendChild(right);
      el.habitList.appendChild(item);
    });

    // Render Archived Habits section
    const archivedHabits = state.habits.filter(h => h.archived);
    el.archivedHabitsWrap.classList.toggle('hidden', archivedHabits.length === 0);
    el.btnToggleArchived.textContent = t('showArchived').replace('{n}', archivedHabits.length);
    el.archivedHabitsList.innerHTML = '';
    archivedHabits.forEach(h => {
      const infoObj = getHabitDisplayInfo(h);
      const row = document.createElement('div');
      row.className = 'archived-item';
      row.innerHTML = `<span>${escapeHtml(infoObj.name)} <small class="cat-badge">${escapeHtml(infoObj.cat)}</small></span>`;
      const resBtn = document.createElement('button');
      resBtn.type = 'button';
      resBtn.className = 'btn btn-outline btn-sm';
      resBtn.textContent = t('restoreHabit');
      resBtn.addEventListener('click', () => {
        h.archived = false;
        commitEntry();
        renderHabits();
        showToast(t('toastRestoredHabit').replace('{name}', infoObj.name));
      });
      row.appendChild(resBtn);
      el.archivedHabitsList.appendChild(row);
    });
  }

  function renderJournal() {
    const day = peekDayRecord(selectedDate);
    el.moodSelector.querySelectorAll('.mood-btn').forEach(btn => {
      btn.classList.toggle('active', day.journal.mood === btn.dataset.mood);
    });
    el.journalGratitude.value = day.journal.gratitude || '';
    el.journalReflection.value = day.journal.reflection || '';
    el.journalDua.value = day.journal.dua || '';
    el.gratitudeCount.textContent = `${(day.journal.gratitude || '').length}/500`;
    el.reflectionCount.textContent = `${(day.journal.reflection || '').length}/500`;
    el.duaCount.textContent = `${(day.journal.dua || '').length}/500`;
    renderJournalPrompt();
  }

  function renderSummaryStrip() {
    const day = peekDayRecord(selectedDate);
    const activeHabits = getActiveHabits();
    const salahDone = countSalahCompleted(day.salah);
    const habitsDone = activeHabits.filter(h => day.habits[h.id]?.completed).length;

    el.todaySalahScore.textContent = `${salahDone} / 5`;
    el.todayHabitsScore.textContent = `${habitsDone} / ${activeHabits.length}`;
    el.todaySalahBar.style.width = `${Math.round((salahDone / 5) * 100)}%`;
    el.todayHabitsBar.style.width = activeHabits.length ? `${Math.round((habitsDone / activeHabits.length) * 100)}%` : '0%';

    const streaks = calculateStreaks();
    el.currentStreakVal.textContent = `${streaks.current} ${streaks.current === 1 ? t('daySingular') : t('dayPlural')}`;

    if (state.lastSyncedAt) {
      const dt = new Date(state.lastSyncedAt);
      el.lastSyncVal.textContent = dt.toLocaleTimeString([], { hour: '2-digit', minute: '2-digit' });
    } else {
      el.lastSyncVal.textContent = t('localOnly');
    }
    renderStorageStats();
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

    // If today isn't fully logged yet, start checking from yesterday
    if (!state.days[today] || !isFullSalahOnTimeDay(state.days[today].salah)) {
      checkDate = shiftDate(today, -1);
    }

    while (state.days[checkDate] && isFullSalahOnTimeDay(state.days[checkDate].salah)) {
      current++;
      checkDate = shiftDate(checkDate, -1);
    }

    // Best streak across all recorded dates
    const sortedDates = Object.keys(state.days).filter(isValidISODate).sort();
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
    const dates = Object.keys(state.days).filter(isValidISODate).sort();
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
    el.kpiBestStreak.textContent = `${calculateStreaks().best} ${t('daysUnit')}`;

    // N-day heatmap (7, 14, or 30)
    const rangeDates = [];
    for (let i = heatmapDays - 1; i >= 0; i--) {
      rangeDates.push(shiftDate(getTodayISO(), -i));
    }

    const todayStr = getTodayISO();
    let html = `<table class="heatmap-table"><thead><tr><th>${t('prayerCol')}</th>`;
    rangeDates.forEach(d => {
      const isTodayCls = d === todayStr ? ' is-today' : '';
      html += `<th><button type="button" class="heatmap-date-btn${isTodayCls}" data-jump-date="${d}" title="${d}">${d.slice(5)}</button></th>`;
    });
    html += `</tr></thead><tbody>`;

    PRAYERS.forEach(p => {
      const prayerLabel = I18N[getLang()].prayers[p.key] || p.key;
      html += `<tr><td>${prayerLabel}</td>`;
      rangeDates.forEach(d => {
        const status = state.days[d]?.salah?.[p.key] || 'Not Logged';
        const cls = status === 'On Time' ? 'OnTime' : status === 'Not Logged' ? 'None' : status;
        const abbr = status === 'Jamaah' ? 'J' : status === 'On Time' ? 'T' : status === 'Qada' ? 'Q' : status === 'Missed' ? 'M' : '–';
        html += `<td><span class="heat-cell heat-${cls}" title="${d} ${p.key}: ${status}">${abbr}</span></td>`;
      });
      html += `</tr>`;
    });
    html += `</tbody></table>`;
    el.salahHeatmap.innerHTML = html;

    el.salahHeatmap.querySelectorAll('.heatmap-date-btn').forEach(btn => {
      btn.addEventListener('click', () => {
        selectedDate = btn.dataset.jumpDate;
        el.datePicker.value = selectedDate;
        document.querySelector('.tab[data-tab="today"]')?.click();
        renderAll();
      });
    });

    // Prayer-by-prayer breakdown
    el.prayerBreakdownList.innerHTML = '';
    if (dates.length === 0) {
      el.prayerBreakdownList.innerHTML = `<p class="card-desc">${t('noAnalyticsYet')}</p>`;
    } else {
      PRAYERS.forEach(p => {
        let logged = 0;
        let onTime = 0;
        let jamaah = 0;
        dates.forEach(d => {
          const st = state.days[d]?.salah?.[p.key];
          if (st && st !== 'Not Logged') {
            logged++;
            if (st === 'On Time' || st === 'Jamaah') onTime++;
            if (st === 'Jamaah') jamaah++;
          }
        });
        const pct = logged ? Math.round((onTime / logged) * 100) : 0;
        const jamaahPct = logged ? Math.round((jamaah / logged) * 100) : 0;
        const label = I18N[getLang()].prayers[p.key] || p.key;
        const row = document.createElement('div');
        row.className = 'habit-bar-row';
        row.innerHTML = `
          <div class="habit-bar-head">
            <span>${label}</span>
            <span>${onTime}/${logged} (${pct}% ${t('statusOnTime')} • ${jamaahPct}% ${t('statusJamaah')})</span>
          </div>
          <div class="progress-track">
            <div class="progress-fill" style="width: ${pct}%"></div>
          </div>
        `;
        el.prayerBreakdownList.appendChild(row);
      });
    }

    // Weekly Comparison & Callout (I15, I20)
    const calcWeekRates = (offsetStart, offsetEnd) => {
      let sTotal = 0, sOn = 0, hTotal = 0, hDone = 0;
      const activeH = getActiveHabits();
      for (let i = offsetStart; i <= offsetEnd; i++) {
        const dStr = shiftDate(todayStr, -i);
        const dObj = state.days[dStr];
        if (!dObj) continue;
        PRAYERS.forEach(p => {
          const st = dObj.salah?.[p.key];
          if (st && st !== 'Not Logged') {
            sTotal++;
            if (st === 'On Time' || st === 'Jamaah') sOn++;
          }
        });
        activeH.forEach(h => {
          hTotal++;
          if (dObj.habits?.[h.id]?.completed) hDone++;
        });
      }
      return {
        salahPct: sTotal ? Math.round((sOn / sTotal) * 100) : 0,
        habitPct: hTotal ? Math.round((hDone / hTotal) * 100) : 0
      };
    };
    const thisWk = calcWeekRates(0, 6);
    const lastWk = calcWeekRates(7, 13);
    el.weeklyComparisonGrid.innerHTML = `
      <div class="mini-stat-box"><strong>${thisWk.salahPct}%</strong><span>${t('thisWeekSalah')}</span></div>
      <div class="mini-stat-box"><strong>${lastWk.salahPct}%</strong><span>${t('lastWeekSalah')}</span></div>
      <div class="mini-stat-box"><strong>${thisWk.habitPct}%</strong><span>${t('thisWeekHabits')}</span></div>
      <div class="mini-stat-box"><strong>${lastWk.habitPct}%</strong><span>${t('lastWeekHabits')}</span></div>
    `;

    // 30-Day Trend Chart (I19)
    let trendHtml = '';
    for (let i = 29; i >= 0; i--) {
      const dStr = shiftDate(todayStr, -i);
      const count = state.days[dStr] ? countSalahCompleted(state.days[dStr].salah) : 0;
      const hPct = Math.max(4, Math.round((count / 5) * 100));
      trendHtml += `<div class="trend-bar-col" title="${dStr}: ${count}/5"><div class="trend-bar-fill${count === 0 ? ' empty' : ''}" style="height:${count === 0 ? 6 : hPct}%"></div></div>`;
    }
    el.scoreTrendChart.innerHTML = trendHtml;

    // Sunnah & Nafl Summary (I16)
    const naflCounts = { sunnah: 0, witr: 0, tahajjud: 0, duha: 0 };
    dates.forEach(d => {
      const s = state.days[d]?.salah || {};
      if (s.sunnah) naflCounts.sunnah++;
      if (s.witr) naflCounts.witr++;
      if (s.tahajjud) naflCounts.tahajjud++;
      if (s.duha) naflCounts.duha++;
    });
    el.naflSummaryGrid.innerHTML = `
      <div class="mini-stat-box"><strong>${naflCounts.sunnah}</strong><span>${t('naflSunnah')}</span></div>
      <div class="mini-stat-box"><strong>${naflCounts.witr}</strong><span>${t('naflWitr')}</span></div>
      <div class="mini-stat-box"><strong>${naflCounts.tahajjud}</strong><span>${t('naflTahajjud')}</span></div>
      <div class="mini-stat-box"><strong>${naflCounts.duha}</strong><span>${t('naflDuha')}</span></div>
    `;

    // Mood Distribution (I17)
    const moodCounts = {};
    let totalMoods = 0;
    dates.forEach(d => {
      const m = state.days[d]?.journal?.mood;
      if (m) {
        moodCounts[m] = (moodCounts[m] || 0) + 1;
        totalMoods++;
      }
    });
    el.moodDistributionList.innerHTML = '';
    if (totalMoods === 0) {
      el.moodDistributionList.innerHTML = `<p class="card-desc">${t('noAnalyticsYet')}</p>`;
    } else {
      Object.entries(moodCounts).sort((a, b) => b[1] - a[1]).forEach(([mood, cnt]) => {
        const pct = Math.round((cnt / totalMoods) * 100);
        const label = t(`mood${mood}`) || mood;
        const row = document.createElement('div');
        row.className = 'habit-bar-row';
        row.innerHTML = `
          <div class="habit-bar-head"><span>${escapeHtml(label)}</span><span>${cnt} (${pct}%)</span></div>
          <div class="progress-track"><div class="progress-fill" style="width:${pct}%"></div></div>
        `;
        el.moodDistributionList.appendChild(row);
      });
    }

    // Habit consistency (B1, B8, I20)
    el.habitAnalyticsList.innerHTML = '';
    const totalDays = Math.max(dates.length, 1);
    const visibleHabits = state.habits.filter(h => {
      const doneCount = dates.filter(d => state.days[d]?.habits?.[h.id]?.completed).length;
      return !(h.archived && doneCount === 0);
    });

    if (dates.length === 0 || visibleHabits.length === 0) {
      el.habitAnalyticsList.innerHTML = `<p class="card-desc">${t('noAnalyticsYet')}</p>`;
      el.analyticsCallout.innerHTML = t('noAnalyticsYet');
    } else {
      let bestHabit = null;
      visibleHabits.forEach(h => {
        const doneCount = dates.filter(d => state.days[d]?.habits?.[h.id]?.completed).length;
        const pct = Math.round((doneCount / totalDays) * 100);
        const infoObj = getHabitDisplayInfo(h);
        if (!bestHabit || doneCount > bestHabit.doneCount) {
          bestHabit = { name: infoObj.name, doneCount, pct };
        }
        const row = document.createElement('div');
        row.className = 'habit-bar-row';
        row.innerHTML = `
          <div class="habit-bar-head">
            <span>${escapeHtml(infoObj.name)} <small class="cat-badge">${escapeHtml(infoObj.cat)}</small></span>
            <span>${doneCount} / ${dates.length} ${t('daysUnit')} (${pct}%)</span>
          </div>
          <div class="progress-track">
            <div class="progress-fill" style="width: ${pct}%"></div>
          </div>
        `;
        el.habitAnalyticsList.appendChild(row);
      });

      // Focus prayer & top habit callout
      let lowestPrayer = null;
      PRAYERS.forEach(p => {
        let logged = 0, onTime = 0;
        dates.forEach(d => {
          const st = state.days[d]?.salah?.[p.key];
          if (st && st !== 'Not Logged') {
            logged++;
            if (st === 'On Time' || st === 'Jamaah') onTime++;
          }
        });
        const pct = logged ? Math.round((onTime / logged) * 100) : 0;
        if (!lowestPrayer || pct < lowestPrayer.pct) {
          lowestPrayer = { name: I18N[getLang()].prayers[p.key] || p.key, pct };
        }
      });
      el.analyticsCallout.innerHTML = `<strong>${t('topHabitLabel')}</strong> ${escapeHtml(bestHabit?.name || '-')} (${bestHabit?.pct || 0}%) &bull; <strong>${t('focusPrayerLabel')}</strong> ${escapeHtml(lowestPrayer?.name || '-')} (${lowestPrayer?.pct || 0}%)`;
    }
  }

  // --- Excel Data Builders ---
  function sanitizeExcelCell(val) {
    if (typeof val !== 'string') return val;
    return /^[=+\-@\t\r]/.test(val) ? `'${val}` : val;
  }

  function unsanitizeExcelCell(val) {
    if (typeof val !== 'string') return String(val ?? '');
    return /^'[=+\-@\t\r]/.test(val) ? val.slice(1) : val;
  }

  function buildSheetRows(forExcel = true) {
    const dates = Object.keys(state.days).filter(isValidISODate).sort((a, b) => b.localeCompare(a));
    const safeCell = (v) => (forExcel ? sanitizeExcelCell(v) : v);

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
        Notes: safeCell(s.notes || '')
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
            Habit_Name: safeCell(h.name),
            Category: h.category,
            Target: safeCell(h.target),
            Completed: entry.completed ? 'Yes' : 'No',
            Progress_Value: safeCell(entry.value || '')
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
          Gratitude: safeCell(j.gratitude || ''),
          Reflection: safeCell(j.reflection || ''),
          Dua_Focus: safeCell(j.dua || '')
        };
      });

    const streaks = calculateStreaks();
    const summaryRows = [
      { Metric: 'Total Days Logged', Value: dates.length },
      { Metric: 'Current Salah Streak (Days)', Value: streaks.current },
      { Metric: 'Best Salah Streak (Days)', Value: streaks.best },
      { Metric: 'Active Habits Tracked', Value: getActiveHabits().length },
      { Metric: 'Last Updated', Value: new Date().toLocaleString() }
    ];

    return {
      Salah_Log: salahRows,
      Personal_Improvement: habitRows,
      Daily_Journal: journalRows,
      Summary: summaryRows
    };
  }

  function getFilteredPreviewRows() {
    const sheets = buildSheetRows(false);
    let allRows = sheets[activeExcelSheet] || [];
    const q = (el.excelSearchInput?.value || '').trim().toLowerCase();
    if (q) {
      allRows = allRows.filter(row =>
        Object.values(row).some(v => String(v ?? '').toLowerCase().includes(q))
      );
    }
    if (excelSortCol && allRows.length && excelSortCol in allRows[0]) {
      allRows = [...allRows].sort((a, b) => {
        const av = String(a[excelSortCol] ?? '');
        const bv = String(b[excelSortCol] ?? '');
        return excelSortDir === 'asc' ? av.localeCompare(bv, undefined, { numeric: true }) : bv.localeCompare(av, undefined, { numeric: true });
      });
    }
    return allRows;
  }

  function renderExcelPreview() {
    const rows = getFilteredPreviewRows();
    el.excelRowCount.textContent = `${rows.length} ${t('rowsUnit')}`;

    if (rows.length === 0) {
      el.excelPreviewTable.innerHTML = `<p style="padding: 20px; margin: 0; color: var(--text-muted);">${t('noPreviewRows').replace('{sheet}', escapeHtml(activeExcelSheet))}</p>`;
      el.excelPagination.classList.add('hidden');
      return;
    }

    const pageSize = 50;
    const totalPages = Math.max(1, Math.ceil(rows.length / pageSize));
    if (excelPage > totalPages) excelPage = totalPages;
    const pagedRows = excelShowAll ? rows : rows.slice((excelPage - 1) * pageSize, excelPage * pageSize);

    el.excelPagination.classList.toggle('hidden', rows.length <= pageSize);
    el.excelPageInfo.textContent = t('pageLabel').replace('{p}', excelPage).replace('{total}', totalPages);
    el.btnPrevPage.disabled = excelPage <= 1 || excelShowAll;
    el.btnNextPage.disabled = excelPage >= totalPages || excelShowAll;

    const headers = Object.keys(rows[0]);
    let html = `<table class="excel-table"><thead><tr>`;
    headers.forEach(h => {
      const indicator = excelSortCol === h ? (excelSortDir === 'asc' ? ' ▲' : ' ▼') : '';
      html += `<th class="sortable" data-sort-col="${escapeHtml(h)}">${escapeHtml(h)}${indicator}</th>`;
    });
    html += `</tr></thead><tbody>`;

    pagedRows.forEach(r => {
      html += `<tr>`;
      headers.forEach(h => {
        html += `<td title="${escapeHtml(String(r[h]))}">${escapeHtml(String(r[h]))}</td>`;
      });
      html += `</tr>`;
    });

    html += `</tbody></table>`;
    el.excelPreviewTable.innerHTML = html;
    el.excelPreviewTable.querySelectorAll('th.sortable').forEach(th => {
      th.addEventListener('click', () => {
        const col = th.dataset.sortCol;
        if (excelSortCol === col) {
          excelSortDir = excelSortDir === 'asc' ? 'desc' : 'asc';
        } else {
          excelSortCol = col;
          excelSortDir = 'asc';
        }
        renderExcelPreview();
      });
    });
  }

  function exportActiveSheetCsv() {
    const rows = getFilteredPreviewRows();
    if (rows.length === 0) {
      showToast(t('noPreviewRows').replace('{sheet}', activeExcelSheet).replace(/<[^>]+>/g, ''));
      return;
    }
    const headers = Object.keys(rows[0]);
    const csvCell = (val) => {
      const safe = sanitizeExcelCell(String(val ?? ''));
      return `"${safe.replace(/"/g, '""')}"`;
    };
    const lines = [
      headers.map(csvCell).join(','),
      ...rows.map(r => headers.map(h => csvCell(r[h])).join(','))
    ];
    const blob = new Blob([lines.join('\r\n')], { type: 'text/csv;charset=utf-8;' });
    const url = URL.createObjectURL(blob);
    const filename = `master-cottage-${activeExcelSheet.toLowerCase()}-${getTodayISO()}.csv`;
    const a = document.createElement('a');
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    showToast(t('toastExportedCsv').replace('{file}', filename));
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
    const filename = `master-cottage-salah-${getTodayISO()}.xlsx`;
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
    if (notify) showToast(t('toastDownloaded').replace('{file}', filename));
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
        suggestedName: 'master-cottage-salah-tracker.xlsx',
        types: [{
          description: 'Excel Workbook',
          accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'] }
        }]
      });
      linkedFileHandle = handle;
      await saveHandleToIDB(handle);
      await writeWorkbookToHandle(handle);
      updateExcelStatusUI(true, handle.name);
      showToast(t('toastLinked').replace('{file}', handle.name));
    } catch (err) {
      if (err.name !== 'AbortError') {
        console.error('File link failed:', err);
        showToast(t('toastLinkFailed'));
      }
    }
  }

  async function handleOpenExistingExcel() {
    if (typeof window.showOpenFilePicker !== 'function') return;
    try {
      const [handle] = await window.showOpenFilePicker({
        types: [{
          description: 'Excel Workbook',
          accept: { 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet': ['.xlsx'] }
        }],
        multiple: false
      });
      if (!handle) return;

      const perm = await handle.requestPermission({ mode: 'readwrite' });
      if (perm !== 'granted') return;

      const file = await handle.getFile();
      const buf = await file.arrayBuffer();
      if (buf.byteLength > 0 && typeof window.XLSX !== 'undefined') {
        await importWorkbookBuffer(buf, handle.name, false);
      }

      linkedFileHandle = handle;
      await saveHandleToIDB(handle);
      await writeWorkbookToHandle(handle);
      updateExcelStatusUI(true, handle.name);
      showToast(t('toastLinked').replace('{file}', handle.name));
    } catch (err) {
      if (err.name !== 'AbortError') {
        console.error('Open & link failed:', err);
        showToast(t('toastImportFailed'));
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
        showToast(t('toastReconnected').replace('{file}', handle.name));
      }
    } catch (err) {
      console.error('Reconnect failed:', err);
    }
  }

  function updateExcelStatusUI(isSynced, fileName = '', needsReconnect = false) {
    linkedFileHandleName = fileName || '';
    needsReconnectHandle = Boolean(needsReconnect && !isSynced && fileName);
    if (isSynced) {
      el.excelStatusDot.classList.add('synced');
      el.excelStatusText.textContent = `${t('syncedPrefix')} ${fileName}`;
      el.btnLinkExcel.textContent = t('changeFile');
      el.btnReconnectExcel.classList.add('hidden');
    } else if (needsReconnectHandle) {
      el.excelStatusDot.classList.remove('synced');
      el.excelStatusText.textContent = `${t('pausedPrefix')} ${fileName}`;
      el.btnLinkExcel.textContent = t('linkExcelFile');
      el.btnReconnectExcel.classList.remove('hidden');
    } else {
      el.excelStatusDot.classList.remove('synced');
      el.excelStatusText.textContent = t('excelNotLinked');
      if (supportsFileSystemAccess()) {
        el.btnLinkExcel.textContent = t('linkExcelFile');
      }
      el.btnReconnectExcel.classList.add('hidden');
    }
    el.excelStatusText.title = el.excelStatusText.textContent;
  }

  // --- Import .xlsx ---
  function parseExcelDate(raw) {
    if (typeof raw === 'number' && Number.isFinite(raw)) {
      const utcMs = Math.round((raw - 25569) * 86400 * 1000);
      const d = new Date(utcMs);
      if (!Number.isNaN(d.getTime())) {
        return d.toISOString().slice(0, 10);
      }
    }
    const str = String(raw ?? '').trim().slice(0, 10);
    return isValidISODate(str) ? str : null;
  }

  async function importWorkbookBuffer(buf, fileName, shouldSyncAfter = true) {
    if (typeof window.XLSX === 'undefined') {
      showToast(t('toastXlsxNotLoaded'));
      return false;
    }

    const wb = window.XLSX.read(buf, { type: 'array' });
    const VALID_SALAH_STATUSES = new Set([...PRAYER_STATUSES, 'Not Logged']);
    const isReplace = el.importModeSelect?.value === 'replace';
    if (isReplace) {
      state.days = {};
    }

    const hashSlug = (str) => {
      const ascii = str.toLowerCase().replace(/[^a-z0-9]+/g, '_').replace(/^_+|_+$/g, '');
      if (ascii) return `h_${ascii}`;
      let h = 0;
      for (let i = 0; i < str.length; i++) {
        h = ((h << 5) - h + str.charCodeAt(i)) | 0;
      }
      return `h_u_${Math.abs(h).toString(36)}`;
    };

    if (wb.Sheets['Salah_Log']) {
      const rows = window.XLSX.utils.sheet_to_json(wb.Sheets['Salah_Log']);
      rows.forEach(r => {
        const dateStr = parseExcelDate(r.Date);
        if (!dateStr) return;
        const day = getDayRecord(dateStr);
        PRAYERS.forEach(p => {
          const val = String(r[p.key] ?? '').trim();
          if (VALID_SALAH_STATUSES.has(val)) day.salah[p.key] = val;
        });
        day.salah.sunnah = r.Sunnah_Rawatib === 'Yes';
        day.salah.witr = r.Witr === 'Yes';
        day.salah.tahajjud = r.Tahajjud === 'Yes';
        day.salah.duha = r.Duha === 'Yes';
        if (r.Notes != null) day.salah.notes = unsanitizeExcelCell(String(r.Notes));
      });
    }

    if (wb.Sheets['Personal_Improvement']) {
      const rows = window.XLSX.utils.sheet_to_json(wb.Sheets['Personal_Improvement']);
      rows.forEach(r => {
        const dateStr = parseExcelDate(r.Date);
        const habitName = unsanitizeExcelCell(String(r.Habit_Name ?? '')).trim();
        if (!dateStr || !habitName) return;
        const day = getDayRecord(dateStr);
        const hid = r.Habit_ID ? String(r.Habit_ID).trim() : hashSlug(habitName);
        const existingHabit = state.habits.find(h => h.id === hid);
        const rawCat = r.Category ? unsanitizeExcelCell(String(r.Category)).trim() : 'Spiritual';
        const validCat = CAT_KEY_MAP[rawCat] ? rawCat : 'Spiritual';
        if (!existingHabit) {
          state.habits.push({
            id: hid,
            name: habitName,
            category: validCat,
            target: r.Target ? unsanitizeExcelCell(String(r.Target)).trim() : 'Daily',
            archived: false
          });
        } else if (existingHabit.archived) {
          existingHabit.archived = false;
        }
        day.habits[hid] = {
          completed: r.Completed === 'Yes',
          value: r.Progress_Value != null ? unsanitizeExcelCell(String(r.Progress_Value)) : ''
        };
      });
    }

    if (wb.Sheets['Daily_Journal']) {
      const rows = window.XLSX.utils.sheet_to_json(wb.Sheets['Daily_Journal']);
      rows.forEach(r => {
        const dateStr = parseExcelDate(r.Date);
        if (!dateStr) return;
        const day = getDayRecord(dateStr);
        day.journal.mood = r.Mood != null ? unsanitizeExcelCell(String(r.Mood)) : '';
        day.journal.gratitude = r.Gratitude != null ? unsanitizeExcelCell(String(r.Gratitude)) : '';
        day.journal.reflection = r.Reflection != null ? unsanitizeExcelCell(String(r.Reflection)) : '';
        day.journal.dua = r.Dua_Focus != null ? unsanitizeExcelCell(String(r.Dua_Focus)) : '';
      });
    }

    saveStateLocal();
    renderAll();
    if (shouldSyncAfter) {
      await syncToExcelIfConfigured();
      showToast(t('toastImported').replace('{file}', fileName));
    }
    return true;
  }

  async function handleImportExcel(e) {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const buf = await file.arrayBuffer();
      await importWorkbookBuffer(buf, file.name, true);
    } catch (err) {
      console.error('Import failed:', err);
      showToast(t('toastImportFailed'));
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

  async function clearHandleFromIDB() {
    try {
      const db = await openHandleDB();
      return new Promise((resolve, reject) => {
        const tx = db.transaction(IDB_STORE, 'readwrite');
        tx.objectStore(IDB_STORE).delete(HANDLE_KEY);
        tx.oncomplete = () => resolve();
        tx.onerror = () => reject(tx.error);
      });
    } catch {
      return undefined;
    }
  }

  // --- PWA Service Worker ---
  function registerServiceWorker() {
    if ('serviceWorker' in navigator && (location.protocol === 'http:' || location.protocol === 'https:')) {
      navigator.serviceWorker.register('./sw.js').then((reg) => {
        reg.addEventListener('updatefound', () => {
          const nw = reg.installing;
          if (!nw) return;
          nw.addEventListener('statechange', () => {
            if (nw.state === 'installed' && navigator.serviceWorker.controller) {
              el.swUpdateBanner.classList.remove('hidden');
            }
          });
        });
      }).catch((err) => {
        console.warn('Service Worker registration skipped:', err);
      });
      el.btnReloadUpdate?.addEventListener('click', () => window.location.reload());
    }
  }

  // --- JSON Backup / Restore / Reset ---
  function handleBackupJson() {
    const blob = new Blob([JSON.stringify(state, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `master-cottage-salah-backup-${getTodayISO()}.json`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
    showToast(t('toastBackupJson'));
  }

  async function handleRestoreJson(e) {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const parsed = JSON.parse(await file.text());
      if (!parsed || typeof parsed !== 'object' || typeof parsed.days !== 'object') {
        throw new Error('Invalid backup structure');
      }
      const isReplace = el.importModeSelect?.value === 'replace';
      const incomingDays = normalizeDays(parsed.days);
      state = {
        habits: isReplace ? normalizeHabits(parsed.habits) : normalizeHabits([...(state.habits || []), ...(parsed.habits || [])].filter((h, idx, arr) => h && h.id && arr.findIndex(x => x.id === h.id) === idx)),
        days: isReplace ? incomingDays : { ...state.days, ...incomingDays },
        settings: { ...state.settings, ...(parsed.settings || {}) },
        lastSyncedAt: parsed.lastSyncedAt || null
      };
      saveStateLocal();
      applyTheme(state.settings.theme || 'light');
      applyLanguage(getLang());
      el.chkAutoDownload.checked = Boolean(state.settings.autoDownload);
      renderAll();
      updateExcelStatusUI(Boolean(linkedFileHandle), linkedFileHandleName, needsReconnectHandle);
      await syncToExcelIfConfigured();
      showToast(t('toastRestoredJson').replace('{file}', file.name));
    } catch (err) {
      console.error('Restore failed:', err);
      showToast(t('toastInvalidJson'));
    } finally {
      e.target.value = '';
    }
  }

  async function handleResetData() {
    const confirmed = window.confirm(t('confirmReset'));
    if (!confirmed) return;
    clearTimeout(syncDebounceTimer);
    pendingSync = false;
    localStorage.removeItem(STORAGE_KEY);
    linkedFileHandle = null;
    linkedFileHandleName = '';
    needsReconnectHandle = false;
    await clearHandleFromIDB();
    state = {
      habits: DEFAULT_HABITS.map(h => ({ ...h })),
      days: {},
      settings: {
        theme: state.settings.theme || 'light',
        lang: getLang(),
        autoDownload: false,
        bannerDismissed: false
      },
      lastSyncedAt: null
    };
    el.chkAutoDownload.checked = false;
    saveStateLocal();
    updateExcelStatusUI(false);
    renderAll();
    showToast(t('toastResetDone'));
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
      const colsXml = headers.map((h, i) => {
        const maxLen = Math.min(48, Math.max(String(h).length + 4, ...def.rows.slice(0, 50).map(r => String(r[h] ?? '').length + 2), 12));
        return `<col min="${i + 1}" max="${i + 1}" width="${maxLen}" customWidth="1"/>`;
      }).join('');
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
      return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><cols>${colsXml}</cols><sheetData>${rowsXml}</sheetData></worksheet>`;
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
  function showToast(msg, undoCallback = null) {
    el.toastMsg.textContent = msg;
    if (typeof undoCallback === 'function') {
      el.toastUndoBtn.classList.remove('hidden');
      el.toastUndoBtn.onclick = () => {
        el.toast.classList.remove('show');
        undoCallback();
      };
    } else {
      el.toastUndoBtn.classList.add('hidden');
      el.toastUndoBtn.onclick = null;
    }
    el.toast.classList.remove('show');
    void el.toast.offsetWidth;
    el.toast.classList.add('show');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.toast.classList.remove('show'), undoCallback ? 5000 : 2800);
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