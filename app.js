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
      btnCopyYesterdaySalah: 'Copy Yesterday',
      toastCopiedSalahYesterday: 'Copied yesterday\'s Salah & Sunnah log',
      toastNothingSalahYesterday: 'No Salah logged yesterday to copy',
      qazaBacklogLabel: 'Qaza Backlog: {n}',
      qazaBacklogTitle: 'Jump to most recent missed prayer ({date})',
      btnRemindersOff: 'Reminders: Off',
      btnRemindersOn: 'Reminders: On',
      btnEditTimes: 'Times',
      btnResetTimes: 'Reset Times',
      prayerFajr: 'Fajr',
      prayerDhuhr: 'Dhuhr',
      prayerAsr: 'Asr',
      prayerMaghrib: 'Maghrib',
      prayerIsha: 'Isha',
      nextPrayerFormat: 'Next: {prayer} at {time} (in {rem})',
      prayerReminderTitle: 'Master Cottage — {prayer} Time',
      prayerReminderBody: 'It is time for {prayer} ({time}). May Allah accept your Salah.',
      toastNotifUnsupported: 'Browser notifications are not supported in this browser.',
      toastNotifDenied: 'Notification permission was denied. Enable it in browser settings.',
      toastRemindersEnabled: 'Local prayer reminders enabled (active while tab is open).',
      toastTimesReset: 'Prayer times reset to defaults.',
      btnUsePrompt: 'Use in Reflection',
      savingIndicator: 'Saving...',
      savedIndicator: 'Saved locally ✓',
      btnTemplates: 'Templates',
      templatesTitle: 'Quick Habit Templates',
      btnBulkSelect: 'Select',
      btnBulkDone: 'Done',
      bulkMoveCat: 'Move Category...',
      btnBulkArchive: 'Archive',
      bulkSelectedCount: '{n} selected',
      toastBulkArchived: 'Archived {n} habit(s)',
      toastBulkMoved: 'Updated category for {n} habit(s)',
      schedDaily: 'Every Day',
      schedMonThu: 'Mon & Thu (Sunnah)',
      schedFriday: 'Fridays Only',
      schedWeekdays: 'Weekdays',
      optionalTodayBadge: 'Optional today',
      dragHandleTitle: 'Drag to reorder',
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
      btnShowPaged: 'Show 50 / page',
      allRowsLabel: 'All {n} rows',
      linkExcelFallbackTitle: 'Direct file linking requires Chrome/Edge on localhost or HTTPS. Click to export .xlsx.',
      ariaFilterHabits: 'Filter habits by category',
      ariaMoodSelector: 'Daily Mood',
      ariaImportMode: 'Excel import mode',
      ariaCloseModal: 'Close dialog',
      ariaDismiss: 'Dismiss',
      shortcutsTitle: 'Keyboard Shortcuts & Tips',
      settingsTitle: 'Display & Accessibility',
      settingCompact: 'Compact Layout Density',
      settingShowHijri: 'Show Hijri Date Badge',
      settingHighContrast: 'High Contrast Mode',
      settingReducedMotion: 'Reduced Motion',
      mobNavToday: 'Today',
      mobNavHabits: 'Habits',
      mobNavAnalytics: 'Analytics',
      mobNavExcel: 'Excel',
      settingsBtnTitle: 'Display & accessibility settings',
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
        'How can you protect your time and heart better tomorrow?',
        'Who can I help, forgive, or make Dua for before sleeping tonight?',
        'Did my actions today align with the character I want before Allah?',
        'What distracted my Khushu today, and how can I remove it tomorrow?'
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
      analyticsScopeLabel: 'Analytics Range:',
      scope30: 'Last 30 Days',
      scope90: 'Last 90 Days',
      scopeAll: 'All Time',
      bestWeakestTitle: 'Best & Weakest Prayer',
      bestWeakestDesc: 'Highest Jamaah/On-Time prayer vs. prayer needing attention.',
      bestPrayerTag: 'Strongest Prayer',
      weakestPrayerTag: 'Needs Attention',
      moodCorrTitle: 'Mood vs. Salah Score',
      moodCorrDesc: 'Average daily Salah completed by recorded mood.',
      avgSalahOutOf5: '{avg} / 5 Salah',
      challengeTitle: '30-Day Goal Challenge',
      challengeDesc: 'Stay consistent for 30 days on your chosen spiritual milestone.',
      chalOntime5: '5/5 On-Time Salah',
      chalFajrJamaah: 'Fajr in Jamaah',
      chalAll5: 'All 5 Prayers Logged',
      challengeProgress: '{done} / 30 days completed ({pct}%)',
      challengeMilestoneDone: 'Milestone Achieved!',
      challengeMilestoneGo: '{left} days to go',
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
      btnEncryptedBackup: 'Encrypted Backup',
      btnImportCsv: 'Import CSV',
      importPreviewTitle: 'Confirm Excel Import',
      btnConfirmImport: 'Confirm Import',
      diffFile: 'File',
      diffMode: 'Import Mode',
      diffNewDays: 'New Days',
      diffOverwriteDays: 'Updated Days',
      diffHabitsFound: 'Habits in File',
      toastImportedCsv: 'Imported CSV: {file}',
      toastEncryptedBackup: 'Encrypted JSON backup downloaded',
      promptEncryptPass: 'Enter a passphrase to encrypt this backup (do not forget it):',
      promptDecryptPass: 'This backup is encrypted. Enter passphrase to restore:',
      toastWrongPass: 'Incorrect passphrase or corrupted encrypted backup.',
      syncDetailFile: 'Linked File',
      syncDetailTime: 'Last Sync',
      syncDetailDays: 'Logged Days',
      syncDetailHabits: 'Habit Entries',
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
      btnCopyYesterdaySalah: 'গতকাল কপি',
      toastCopiedSalahYesterday: 'গতকালের সালাহ ও সুন্নাহ লগ কপি হয়েছে',
      toastNothingSalahYesterday: 'কপি করার মতো গতকালের কোনো সালাহ লগ নেই',
      qazaBacklogLabel: 'কাযা বাকি: {n}',
      qazaBacklogTitle: 'সর্বশেষ মিস হওয়া নামাযের দিনে যান ({date})',
      btnRemindersOff: 'রিমাইন্ডার: বন্ধ',
      btnRemindersOn: 'রিমাইন্ডার: চালু',
      btnEditTimes: 'সময়সূচি',
      btnResetTimes: 'ডিফল্ট সময়',
      prayerFajr: 'ফজর',
      prayerDhuhr: 'যোহর',
      prayerAsr: 'আসর',
      prayerMaghrib: 'মাগরিব',
      prayerIsha: 'ইশা',
      nextPrayerFormat: 'পরবর্তী: {prayer} — {time} ({rem} বাকি)',
      prayerReminderTitle: 'Master Cottage — {prayer}-এর সময়',
      prayerReminderBody: '{prayer} ({time})-এর ওয়াক্ত হয়েছে। আল্লাহ আপনার সালাহ কবুল করুন।',
      toastNotifUnsupported: 'এই ব্রাউজারে নোটিফিকেশন সাপোর্ট করে না।',
      toastNotifDenied: 'নোটিফিকেশন অনুমতি বন্ধ আছে। ব্রাউজার সেটিংস থেকে চালু করুন।',
      toastRemindersEnabled: 'লোকাল সালাহ রিমাইন্ডার চালু হয়েছে (ট্যাব খোলা থাকলে কাজ করবে)।',
      toastTimesReset: 'নামাযের সময়সূচি ডিফল্টে রিসেট হয়েছে।',
      btnUsePrompt: 'রিফ্লেকশনে ব্যবহার করুন',
      savingIndicator: 'সেভ হচ্ছে...',
      savedIndicator: 'লোকালি সেভ হয়েছে ✓',
      btnTemplates: 'টেমপ্লেট',
      templatesTitle: 'দ্রুত অভ্যাস টেমপ্লেট',
      btnBulkSelect: 'নির্বাচন',
      btnBulkDone: 'সম্পন্ন',
      bulkMoveCat: 'ক্যাটাগরি পরিবর্তন...',
      btnBulkArchive: 'আর্কাইভ',
      bulkSelectedCount: '{n}টি নির্বাচিত',
      toastBulkArchived: '{n}টি অভ্যাস আর্কাইভ হয়েছে',
      toastBulkMoved: '{n}টি অভ্যাসের ক্যাটাগরি পরিবর্তন হয়েছে',
      schedDaily: 'প্রতিদিন',
      schedMonThu: 'সোম ও বৃহঃ (সুন্নাহ)',
      schedFriday: 'শুধুমাত্র শুক্রবার',
      schedWeekdays: 'সপ্তাহের কর্মদিবস',
      optionalTodayBadge: 'আজ ঐচ্ছিক',
      dragHandleTitle: 'সাজাতে ড্র্যাগ করুন',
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
      btnShowPaged: 'প্রতি পৃষ্ঠায় ৫০টি',
      allRowsLabel: 'মোট {n}টি সারি',
      linkExcelFallbackTitle: 'সরাসরি ফাইল লিংক করতে Chrome/Edge (HTTPS বা localhost) প্রয়োজন। .xlsx ডাউনলোড করতে ক্লিক করুন।',
      ariaFilterHabits: 'ক্যাটাগরি অনুযায়ী অভ্যাস ফিল্টার করুন',
      ariaMoodSelector: 'দৈনিক মনোভাব',
      ariaImportMode: 'এক্সেল ইমপোর্ট মোড',
      ariaCloseModal: 'বন্ধ করুন',
      ariaDismiss: 'বাতিল করুন',
      shortcutsTitle: 'কীবোর্ড শর্টকাট ও টিপস',
      settingsTitle: 'ডিসপ্লে ও অ্যাক্সেসিবিলিটি',
      settingCompact: 'কমপ্যাক্ট লেআউট',
      settingShowHijri: 'হিজরি তারিখ দেখান',
      settingHighContrast: 'হাই কন্ট্রাস্ট মোড',
      settingReducedMotion: 'অ্যানিমেশন কমান (Reduced Motion)',
      mobNavToday: 'আজ',
      mobNavHabits: 'অভ্যাস',
      mobNavAnalytics: 'বিশ্লেষণ',
      mobNavExcel: 'এক্সেল',
      settingsBtnTitle: 'ডিসপ্লে ও অ্যাক্সেসিবিলিটি সেটিংস',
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
        'আগামীকাল আপনার সময় ও ঈমান রক্ষায় কোন পরিবর্তন আনতে চান?',
        'আজ রাতে ঘুমানোর আগে কাকে সাহায্য, ক্ষমা বা দোয়ায় স্মরণ করতে পারি?',
        'আজকের কাজগুলো কি আল্লাহর সন্তুষ্টি ও উত্তম চরিত্রের সাথে সামঞ্জস্যপূর্ণ ছিল?',
        'আজ নামাযে খুশু নষ্ট করেছে কোন বিষয়টি, এবং আগামীকাল কীভাবে তা দূর করব?'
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
      analyticsScopeLabel: 'বিশ্লেষণের সময়কাল:',
      scope30: 'গত ৩০ দিন',
      scope90: 'গত ৯০ দিন',
      scopeAll: 'সব সময়',
      bestWeakestTitle: 'সেরা ও দুর্বলতম নামায',
      bestWeakestDesc: 'সর্বোচ্চ সময়মতো আদায়কৃত বনাম মনোযোগ প্রয়োজন এমন নামায।',
      bestPrayerTag: 'সবচেয়ে নিয়মিত',
      weakestPrayerTag: 'মনোযোগ প্রয়োজন',
      moodCorrTitle: 'মনোভাব বনাম সালাহ স্কোর',
      moodCorrDesc: 'প্রতিটি মানসিক অবস্থায় গড় দৈনিক সালাহ আদায়।',
      avgSalahOutOf5: 'গড় {avg} / ৫ ওয়াক্ত',
      challengeTitle: '৩০ দিনের লক্ষ্য চ্যালেঞ্জ',
      challengeDesc: 'নির্বাচিত লক্ষ্য অনুযায়ী টানা ৩০ দিনের অগ্রগতি দেখুন।',
      chalOntime5: '৫/৫ ওয়াক্ত সময়মতো',
      chalFajrJamaah: 'ফজর জামাতে আদায়',
      chalAll5: 'সব ৫ ওয়াক্ত লগ করা',
      challengeProgress: '{done} / ৩০ দিন সম্পন্ন ({pct}%)',
      challengeMilestoneDone: 'লক্ষ্য অর্জিত হয়েছে!',
      challengeMilestoneGo: 'আরও {left} দিন বাকি',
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
      btnEncryptedBackup: 'এনক্রিপ্টেড ব্যাকআপ',
      btnImportCsv: 'CSV ইমপোর্ট',
      importPreviewTitle: 'এক্সেল ইমপোর্ট নিশ্চিত করুন',
      btnConfirmImport: 'ইমপোর্ট করুন',
      diffFile: 'ফাইল',
      diffMode: 'ইমপোর্ট মোড',
      diffNewDays: 'নতুন দিন',
      diffOverwriteDays: 'আপডেট হবে',
      diffHabitsFound: 'ফাইলের অভ্যাস',
      toastImportedCsv: 'CSV ইমপোর্ট হয়েছে: {file}',
      toastEncryptedBackup: 'এনক্রিপ্টেড JSON ব্যাকআপ ডাউনলোড হয়েছে',
      promptEncryptPass: 'ব্যাকআপ এনক্রিপ্ট করতে একটি পাসফ্রেজ দিন (মনে রাখুন):',
      promptDecryptPass: 'এই ব্যাকআপটি এনক্রিপ্টেড। রিস্টোর করতে পাসফ্রেজ দিন:',
      toastWrongPass: 'ভুল পাসফ্রেজ অথবা ফাইলটি ক্ষতিগ্রস্ত।',
      syncDetailFile: 'সংযুক্ত ফাইল',
      syncDetailTime: 'সর্বশেষ সিঙ্ক',
      syncDetailDays: 'লগ করা দিন',
      syncDetailHabits: 'অভ্যাস এন্ট্রি',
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

  function formatMsg(key, params = {}) {
    let str = String(t(key));
    Object.entries(params).forEach(([k, v]) => {
      str = str.replace(new RegExp(`\\{${k}\\}`, 'g'), String(v ?? ''));
    });
    return str;
  }

  // Application State
  let state = loadState();
  let selectedDate = getTodayISO();
  let lastKnownToday = selectedDate;
  let activeExcelSheet = 'Salah_Log';
  let activeHabitFilter = 'All';
  let heatmapDays = 14;
  let analyticsScopeDays = 'all';
  let excelSortCol = null;
  let excelSortDir = 'desc';
  let excelPage = 1;
  let excelShowAll = false;
  const hiddenPreviewCols = new Set();
  let pendingImportBuf = null;
  let pendingImportName = '';
  let promptIndex = 0;
  let deferredInstallPrompt = null;
  let lastClearSnapshot = null;
  let linkedFileHandle = null;
  let linkedFileHandleName = '';
  let needsReconnectHandle = false;
  let editingHabitId = null;
  let bulkSelectMode = false;
  const bulkSelectedHabitIds = new Set();
  let draggedHabitId = null;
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
    qazaBacklogBadge: document.getElementById('qazaBacklogBadge'),
    btnMarkAllOnTime: document.getElementById('btnMarkAllOnTime'),
    btnMarkRemainingJamaah: document.getElementById('btnMarkRemainingJamaah'),
    btnCopyYesterdaySalah: document.getElementById('btnCopyYesterdaySalah'),
    btnClearSalahDay: document.getElementById('btnClearSalahDay'),
    btnPrintToday: document.getElementById('btnPrintToday'),
    btnToggleNafl: document.getElementById('btnToggleNafl'),
    naflGridWrap: document.getElementById('naflGridWrap'),
    naflCountBadge: document.getElementById('naflCountBadge'),
    chkSunnah: document.getElementById('chkSunnah'),
    chkWitr: document.getElementById('chkWitr'),
    chkTahajjud: document.getElementById('chkTahajjud'),
    chkDuha: document.getElementById('chkDuha'),
    salahNotes: document.getElementById('salahNotes'),
    salahSaveStatus: document.getElementById('salahSaveStatus'),
    salahNotesCount: document.getElementById('salahNotesCount'),

    nextPrayerText: document.getElementById('nextPrayerText'),
    btnTogglePrayerReminder: document.getElementById('btnTogglePrayerReminder'),
    btnTogglePrayerTimes: document.getElementById('btnTogglePrayerTimes'),
    prayerTimesPanel: document.getElementById('prayerTimesPanel'),
    prayerTimesGrid: document.getElementById('prayerTimesGrid'),
    btnResetPrayerTimes: document.getElementById('btnResetPrayerTimes'),

    habitList: document.getElementById('habitList'),
    habitFilterPills: document.getElementById('habitFilterPills'),
    archivedHabitsWrap: document.getElementById('archivedHabitsWrap'),
    btnToggleArchived: document.getElementById('btnToggleArchived'),
    archivedHabitsList: document.getElementById('archivedHabitsList'),
    btnCopyYesterdayHabits: document.getElementById('btnCopyYesterdayHabits'),
    btnCheckAllHabits: document.getElementById('btnCheckAllHabits'),
    btnToggleTemplates: document.getElementById('btnToggleTemplates'),
    habitTemplatesDrawer: document.getElementById('habitTemplatesDrawer'),
    habitTemplatesGrid: document.getElementById('habitTemplatesGrid'),
    btnToggleBulkHabits: document.getElementById('btnToggleBulkHabits'),
    bulkHabitsBar: document.getElementById('bulkHabitsBar'),
    bulkSelectedCount: document.getElementById('bulkSelectedCount'),
    bulkCategorySelect: document.getElementById('bulkCategorySelect'),
    btnBulkArchive: document.getElementById('btnBulkArchive'),
    btnOpenAddHabit: document.getElementById('btnOpenAddHabit'),
    addHabitForm: document.getElementById('addHabitForm'),
    btnSubmitHabit: document.getElementById('btnSubmitHabit'),
    btnCancelAddHabit: document.getElementById('btnCancelAddHabit'),
    newHabitName: document.getElementById('newHabitName'),
    newHabitCategory: document.getElementById('newHabitCategory'),
    newHabitTarget: document.getElementById('newHabitTarget'),
    newHabitSchedule: document.getElementById('newHabitSchedule'),
    targetPresetChips: document.getElementById('targetPresetChips'),

    moodSelector: document.getElementById('moodSelector'),
    journalSaveStatus: document.getElementById('journalSaveStatus'),
    journalPromptCounter: document.getElementById('journalPromptCounter'),
    journalPromptText: document.getElementById('journalPromptText'),
    btnPrevPrompt: document.getElementById('btnPrevPrompt'),
    btnNextPrompt: document.getElementById('btnNextPrompt'),
    btnUsePrompt: document.getElementById('btnUsePrompt'),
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
    btnOpenSettings: document.getElementById('btnOpenSettings'),
    settingsModal: document.getElementById('settingsModal'),
    btnCloseSettings: document.getElementById('btnCloseSettings'),
    chkCompactDensity: document.getElementById('chkCompactDensity'),
    chkShowHijri: document.getElementById('chkShowHijri'),
    chkHighContrast: document.getElementById('chkHighContrast'),
    chkReducedMotion: document.getElementById('chkReducedMotion'),
    mobileBottomNav: document.getElementById('mobileBottomNav'),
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
    analyticsScopeRange: document.getElementById('analyticsScopeRange'),
    printReportDate: document.getElementById('printReportDate'),
    btnPrintAnalytics: document.getElementById('btnPrintAnalytics'),
    salahHeatmap: document.getElementById('salahHeatmap'),
    prayerBreakdownList: document.getElementById('prayerBreakdownList'),
    weeklyComparisonGrid: document.getElementById('weeklyComparisonGrid'),
    analyticsCallout: document.getElementById('analyticsCallout'),
    scoreTrendChart: document.getElementById('scoreTrendChart'),
    naflSummaryGrid: document.getElementById('naflSummaryGrid'),
    moodDistributionList: document.getElementById('moodDistributionList'),
    bestWeakestPrayerCard: document.getElementById('bestWeakestPrayerCard'),
    moodCorrelationList: document.getElementById('moodCorrelationList'),
    challengeTypeSelect: document.getElementById('challengeTypeSelect'),
    challengeBody: document.getElementById('challengeBody'),
    habitAnalyticsList: document.getElementById('habitAnalyticsList'),

    sheetTabs: document.getElementById('sheetTabs'),
    excelSearchInput: document.getElementById('excelSearchInput'),
    excelDateFrom: document.getElementById('excelDateFrom'),
    excelDateTo: document.getElementById('excelDateTo'),
    importModeSelect: document.getElementById('importModeSelect'),
    excelRowCount: document.getElementById('excelRowCount'),
    syncDetailsPopover: document.getElementById('syncDetailsPopover'),
    excelColToggles: document.getElementById('excelColToggles'),
    inputImportCsv: document.getElementById('inputImportCsv'),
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
    btnEncryptedBackupJson: document.getElementById('btnEncryptedBackupJson'),
    inputRestoreJson: document.getElementById('inputRestoreJson'),
    btnResetData: document.getElementById('btnResetData'),
    importPreviewModal: document.getElementById('importPreviewModal'),
    importPreviewBody: document.getElementById('importPreviewBody'),
    btnConfirmImport: document.getElementById('btnConfirmImport'),
    btnCancelImport: document.getElementById('btnCancelImport'),
    btnCancelImportX: document.getElementById('btnCancelImportX'),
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
    applyDisplaySettings();
    applyLanguage(getLang());
    el.chkAutoDownload.checked = Boolean(state.settings.autoDownload);
    if (state.settings.bannerDismissed) {
      el.syncBanner.classList.add('hidden');
    }

    if (!supportsFileSystemAccess()) {
      el.fsApiFallbackNote.classList.remove('hidden');
      el.btnLinkExcel.textContent = t('exportXlsx');
      el.btnLinkExcel.title = t('linkExcelFallbackTitle');
    } else {
      el.btnOpenExcel.classList.remove('hidden');
      await checkSavedFileHandle();
    }

    el.datePicker.max = getTodayISO();
    el.datePicker.value = selectedDate;
    initNaflCollapse();
    initPrayerTimesFeature();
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
        el.mobileBottomNav?.querySelectorAll('.mob-nav-btn').forEach(mb => {
          mb.classList.toggle('active', mb.dataset.mobTab === target);
        });
      });
    });

    // Mobile Sticky Bottom Nav (I25)
    el.mobileBottomNav?.querySelectorAll('.mob-nav-btn').forEach(mb => {
      mb.addEventListener('click', () => {
        const dest = mb.dataset.mobTab;
        if (dest === 'habits') {
          document.querySelector('.tab[data-tab="today"]')?.click();
          el.habitList?.closest('.card')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
        } else {
          document.querySelector(`.tab[data-tab="${dest}"]`)?.click();
          window.scrollTo({ top: 0, behavior: 'smooth' });
        }
        el.mobileBottomNav.querySelectorAll('.mob-nav-btn').forEach(x => x.classList.toggle('active', x === mb));
      });
    });

    // Touch Swipe to Change Day (I26)
    let swipeStartX = 0;
    let swipeStartY = 0;
    const swipeZone = document.querySelector('.summary-strip') || el.datePicker?.closest('.subbar');
    swipeZone?.addEventListener('touchstart', (e) => {
      if (e.touches.length !== 1) return;
      swipeStartX = e.touches[0].clientX;
      swipeStartY = e.touches[0].clientY;
    }, { passive: true });
    swipeZone?.addEventListener('touchend', (e) => {
      if (!swipeStartX || e.changedTouches.length !== 1) return;
      const dx = e.changedTouches[0].clientX - swipeStartX;
      const dy = e.changedTouches[0].clientY - swipeStartY;
      swipeStartX = 0;
      if (Math.abs(dx) > 65 && Math.abs(dy) < 45) {
        if (dx > 0) el.btnPrevDay?.click();
        else el.btnNextDay?.click();
      }
    }, { passive: true });

    // Settings & Accessibility Modal (I27, I30)
    el.btnOpenSettings?.addEventListener('click', () => {
      el.settingsModal?.classList.remove('hidden');
    });
    el.btnCloseSettings?.addEventListener('click', () => el.settingsModal?.classList.add('hidden'));
    el.settingsModal?.addEventListener('click', (e) => {
      if (e.target === el.settingsModal) el.settingsModal.classList.add('hidden');
    });
    const bindSettingToggle = (chk, key) => {
      chk?.addEventListener('change', () => {
        state.settings[key] = chk.checked;
        applyDisplaySettings();
        saveStateLocal();
      });
    };
    bindSettingToggle(el.chkCompactDensity, 'compactDensity');
    bindSettingToggle(el.chkShowHijri, 'showHijri');
    bindSettingToggle(el.chkHighContrast, 'highContrast');
    bindSettingToggle(el.chkReducedMotion, 'reducedMotion');

    enableRovingTabindex(el.habitFilterPills, '.filter-pill');
    enableRovingTabindex(el.moodSelector, '.mood-btn');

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

    el.btnCopyYesterdaySalah.addEventListener('click', () => {
      const yest = shiftDate(selectedDate, -1);
      const ySalah = state.days[yest]?.salah;
      const hasAny = ySalah && (
        PRAYERS.some(p => ySalah[p.key] && ySalah[p.key] !== 'Not Logged')
        || ySalah.sunnah || ySalah.witr || ySalah.tahajjud || ySalah.duha
      );
      if (!hasAny) {
        showToast(t('toastNothingSalahYesterday'));
        return;
      }
      const day = getDayRecord(selectedDate);
      const snapshotDate = selectedDate;
      lastClearSnapshot = JSON.parse(JSON.stringify(day.salah));
      PRAYERS.forEach(p => { day.salah[p.key] = ySalah[p.key] || 'Not Logged'; });
      day.salah.sunnah = Boolean(ySalah.sunnah);
      day.salah.witr = Boolean(ySalah.witr);
      day.salah.tahajjud = Boolean(ySalah.tahajjud);
      day.salah.duha = Boolean(ySalah.duha);
      renderSalah();
      commitEntry();
      showToast(t('toastCopiedSalahYesterday'), () => {
        if (!lastClearSnapshot) return;
        const targetDay = getDayRecord(snapshotDate);
        targetDay.salah = lastClearSnapshot;
        lastClearSnapshot = null;
        renderSalah();
        commitEntry();
      });
    });

    el.qazaBacklogBadge.addEventListener('click', () => {
      const targetDate = el.qazaBacklogBadge.dataset.targetDate;
      if (!targetDate) return;
      flushPendingSync();
      closeHabitForm();
      selectedDate = targetDate;
      el.datePicker.value = selectedDate;
      renderAll();
    });

    el.btnToggleNafl.addEventListener('click', () => {
      const isExpanded = el.btnToggleNafl.getAttribute('aria-expanded') === 'true';
      const next = !isExpanded;
      el.btnToggleNafl.setAttribute('aria-expanded', next ? 'true' : 'false');
      el.naflGridWrap.classList.toggle('hidden', !next);
      try { localStorage.setItem('mc_nafl_collapsed', next ? '0' : '1'); } catch {}
    });

    // Prayer Times & Reminders (I4)
    el.btnTogglePrayerTimes.addEventListener('click', () => {
      const isOpen = !el.prayerTimesPanel.classList.contains('hidden');
      el.prayerTimesPanel.classList.toggle('hidden', isOpen);
      el.btnTogglePrayerTimes.setAttribute('aria-expanded', isOpen ? 'false' : 'true');
    });

    el.prayerTimesGrid.querySelectorAll('input[data-prayer-time]').forEach(inp => {
      inp.addEventListener('change', () => {
        const times = loadPrayerTimes();
        if (inp.value) {
          times[inp.dataset.prayerTime] = inp.value;
          savePrayerTimes(times);
          updateNextPrayerBanner();
        }
      });
    });

    el.btnResetPrayerTimes.addEventListener('click', () => {
      savePrayerTimes({ ...DEFAULT_PRAYER_TIMES });
      renderPrayerTimesInputs();
      updateNextPrayerBanner();
      showToast(t('toastTimesReset'));
    });

    el.btnTogglePrayerReminder.addEventListener('click', async () => {
      const currentlyOn = localStorage.getItem('mc_prayer_reminders') === '1';
      if (currentlyOn) {
        localStorage.setItem('mc_prayer_reminders', '0');
        updateReminderButtonUI();
        return;
      }
      if (!('Notification' in window)) {
        showToast(t('toastNotifUnsupported'));
        return;
      }
      let perm = Notification.permission;
      if (perm === 'default') {
        perm = await Notification.requestPermission();
      }
      if (perm !== 'granted') {
        showToast(t('toastNotifDenied'));
        return;
      }
      localStorage.setItem('mc_prayer_reminders', '1');
      updateReminderButtonUI();
      showToast(t('toastRemindersEnabled'));
      checkPrayerReminderNotification();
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
        updateNaflSummary(day.salah);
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
      updateCharCount(el.salahNotesCount, el.salahNotes.value.length, 200);
      setNotesSaveState('salah', 'saving');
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
      if (wasOpen && !wasEditing) {
        el.addHabitForm.classList.add('hidden');
        el.btnOpenAddHabit.setAttribute('aria-expanded', 'false');
        return;
      }
      editingHabitId = null;
      if (wasEditing) el.addHabitForm.reset();
      el.btnSubmitHabit.textContent = t('btnSaveHabit');
      el.addHabitForm.classList.remove('hidden');
      el.btnOpenAddHabit.setAttribute('aria-expanded', 'true');
      el.newHabitName.focus();
    });
    el.btnCancelAddHabit.addEventListener('click', closeHabitForm);
    el.addHabitForm.addEventListener('submit', (e) => {
      e.preventDefault();
      const name = el.newHabitName.value.trim();
      if (!name) return;
      const category = el.newHabitCategory.value;
      const target = el.newHabitTarget.value.trim() || 'Daily';
      const schedule = el.newHabitSchedule?.value || 'daily';

      if (editingHabitId) {
        const existing = state.habits.find(h => h.id === editingHabitId);
        if (existing) {
          existing.name = name;
          existing.category = category;
          existing.target = target;
          existing.schedule = schedule;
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
        schedule,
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
      const nowHidden = el.archivedHabitsList.classList.toggle('hidden');
      el.btnToggleArchived.setAttribute('aria-expanded', nowHidden ? 'false' : 'true');
    });

    // Habit Templates Drawer (I9) & Bulk Actions (I12)
    el.btnToggleTemplates?.addEventListener('click', () => {
      const nowHidden = el.habitTemplatesDrawer.classList.toggle('hidden');
      el.btnToggleTemplates.setAttribute('aria-expanded', nowHidden ? 'false' : 'true');
      if (!nowHidden) renderHabitTemplates();
    });

    el.btnToggleBulkHabits?.addEventListener('click', () => {
      bulkSelectMode = !bulkSelectMode;
      bulkSelectedHabitIds.clear();
      el.btnToggleBulkHabits.setAttribute('aria-pressed', bulkSelectMode ? 'true' : 'false');
      el.btnToggleBulkHabits.textContent = t(bulkSelectMode ? 'btnBulkDone' : 'btnBulkSelect');
      el.bulkHabitsBar.classList.toggle('hidden', !bulkSelectMode);
      updateBulkBarCount();
      renderHabits();
    });

    el.bulkCategorySelect?.addEventListener('change', () => {
      const cat = el.bulkCategorySelect.value;
      if (!cat || bulkSelectedHabitIds.size === 0) return;
      let count = 0;
      state.habits.forEach(h => {
        if (bulkSelectedHabitIds.has(h.id)) {
          h.category = cat;
          h.customized = true;
          count++;
        }
      });
      el.bulkCategorySelect.value = '';
      bulkSelectedHabitIds.clear();
      updateBulkBarCount();
      renderHabits();
      commitEntry();
      showToast(formatMsg('toastBulkMoved', { n: count }));
    });

    el.btnBulkArchive?.addEventListener('click', () => {
      if (bulkSelectedHabitIds.size === 0) return;
      let count = 0;
      state.habits.forEach(h => {
        if (bulkSelectedHabitIds.has(h.id)) {
          h.archived = true;
          count++;
        }
      });
      bulkSelectedHabitIds.clear();
      updateBulkBarCount();
      renderHabits();
      commitEntry();
      showToast(formatMsg('toastBulkArchived', { n: count }));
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
        if (countEl) updateCharCount(countEl, inputEl.value.length, 500);
        setNotesSaveState('journal', 'saving');
        commitEntryDebounced();
      });
    };
    bindJournalInput(el.journalGratitude, el.gratitudeCount, 'gratitude');
    bindJournalInput(el.journalReflection, el.reflectionCount, 'reflection');
    bindJournalInput(el.journalDua, el.duaCount, 'dua');

    el.btnPrevPrompt.addEventListener('click', () => {
      const prompts = I18N[getLang()].journalPrompts || I18N.en.journalPrompts;
      promptIndex = (promptIndex - 1 + prompts.length) % prompts.length;
      renderJournalPrompt();
    });

    el.btnNextPrompt.addEventListener('click', () => {
      const prompts = I18N[getLang()].journalPrompts || I18N.en.journalPrompts;
      promptIndex = (promptIndex + 1) % prompts.length;
      renderJournalPrompt();
    });

    el.btnUsePrompt.addEventListener('click', () => {
      const promptText = el.journalPromptText.textContent.trim();
      if (!promptText) return;
      const cur = el.journalReflection.value.trim();
      const nextVal = cur ? `${promptText}\n${cur}` : `${promptText}\n`;
      const clipped = nextVal.slice(0, 500);
      el.journalReflection.value = clipped;
      const day = getDayRecord(selectedDate);
      day.journal.reflection = clipped;
      updateCharCount(el.reflectionCount, clipped.length, 500);
      setNotesSaveState('journal', 'saving');
      commitEntryDebounced();
      el.journalReflection.focus();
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
        if (el.settingsModal && !el.settingsModal.classList.contains('hidden')) {
          el.settingsModal.classList.add('hidden');
          return;
        }
        if (el.importPreviewModal && !el.importPreviewModal.classList.contains('hidden')) {
          el.importPreviewModal.classList.add('hidden');
          return;
        }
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

    el.analyticsScopeRange?.querySelectorAll('button[data-scope]').forEach(btn => {
      btn.addEventListener('click', () => {
        analyticsScopeDays = btn.dataset.scope || 'all';
        el.analyticsScopeRange.querySelectorAll('button').forEach(b => {
          b.classList.toggle('btn-primary', b === btn);
          b.classList.toggle('btn-outline', b !== btn);
        });
        renderAnalytics();
      });
    });

    el.challengeTypeSelect?.addEventListener('change', () => {
      try { localStorage.setItem('mc_challenge_type', el.challengeTypeSelect.value); } catch {}
      renderAnalytics();
    });

    // Excel Preview Search, Pagination & CSV Export
    el.excelSearchInput.addEventListener('input', () => {
      excelPage = 1;
      renderExcelPreview();
    });
    el.excelDateFrom?.addEventListener('change', () => { excelPage = 1; renderExcelPreview(); });
    el.excelDateTo?.addEventListener('change', () => { excelPage = 1; renderExcelPreview(); });
    el.excelRowCount?.addEventListener('click', () => {
      if (!el.syncDetailsPopover) return;
      const nowHidden = el.syncDetailsPopover.classList.toggle('hidden');
      if (!nowHidden) renderSyncDetailsPopover();
    });
    el.inputImportCsv?.addEventListener('change', handleImportCsv);
    el.btnEncryptedBackupJson?.addEventListener('click', handleEncryptedBackupJson);

    const closeImportModal = () => {
      pendingImportBuf = null;
      pendingImportName = '';
      el.importPreviewModal?.classList.add('hidden');
    };
    el.btnCancelImport?.addEventListener('click', closeImportModal);
    el.btnCancelImportX?.addEventListener('click', closeImportModal);
    el.importPreviewModal?.addEventListener('click', (e) => {
      if (e.target === el.importPreviewModal) closeImportModal();
    });
    el.btnConfirmImport?.addEventListener('click', async () => {
      if (!pendingImportBuf) return;
      const buf = pendingImportBuf;
      const name = pendingImportName;
      closeImportModal();
      await importWorkbookBuffer(buf, name, true);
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

  function applyDisplaySettings() {
    const s = state.settings || {};
    const root = document.documentElement;
    if (s.compactDensity) root.setAttribute('data-density', 'compact');
    else root.removeAttribute('data-density');
    if (s.highContrast) root.setAttribute('data-contrast', 'high');
    else root.removeAttribute('data-contrast');
    if (s.reducedMotion) root.setAttribute('data-motion', 'reduced');
    else root.removeAttribute('data-motion');
    const showHijri = s.showHijri !== false;
    el.hijriDate?.classList.toggle('hidden', !showHijri);
    if (el.chkCompactDensity) el.chkCompactDensity.checked = Boolean(s.compactDensity);
    if (el.chkShowHijri) el.chkShowHijri.checked = showHijri;
    if (el.chkHighContrast) el.chkHighContrast.checked = Boolean(s.highContrast);
    if (el.chkReducedMotion) el.chkReducedMotion.checked = Boolean(s.reducedMotion);
  }

  function enableRovingTabindex(container, selector) {
    if (!container) return;
    container.addEventListener('keydown', (e) => {
      if (e.key !== 'ArrowRight' && e.key !== 'ArrowLeft') return;
      const items = Array.from(container.querySelectorAll(selector));
      const idx = items.indexOf(document.activeElement);
      if (idx < 0 || items.length < 2) return;
      e.preventDefault();
      const nextIdx = e.key === 'ArrowRight' ? (idx + 1) % items.length : (idx - 1 + items.length) % items.length;
      items[nextIdx].focus();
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
      el.btnLinkExcel.title = t('linkExcelFallbackTitle');
    } else if (!linkedFileHandle) {
      el.btnLinkExcel.textContent = t('linkExcelFile');
      el.btnLinkExcel.title = '';
    }
    el.btnReconnectExcel.textContent = t('reconnect');
    el.btnOpenExcel.textContent = t('openExcel');
    el.btnSubmitHabit.textContent = editingHabitId ? t('btnUpdateHabit') : t('btnSaveHabit');
    el.hijriDate.title = t('hijriTitle');
    el.btnDismissBanner.setAttribute('aria-label', t('dismissBanner'));
    el.habitFilterPills?.setAttribute('aria-label', t('ariaFilterHabits'));
    el.moodSelector?.setAttribute('aria-label', t('ariaMoodSelector'));
    el.importModeSelect?.setAttribute('aria-label', t('ariaImportMode'));
    el.btnCloseShortcuts?.setAttribute('aria-label', t('ariaCloseModal'));
    el.btnDismissBackupReminder?.setAttribute('aria-label', t('ariaDismiss'));
    el.btnPrevDay.title = t('prevDayTitle');
    el.btnNextDay.title = t('nextDayTitle');
    el.btnExportExcel.title = t('exportXlsxTitle');
    el.btnThemeToggle.title = t('themeToggleTitle');
    el.btnLangToggle.title = t('langToggleTitle');
    el.btnShortcutsHelp.title = t('shortcutsHelpTitle');
    if (el.btnOpenSettings) el.btnOpenSettings.title = t('settingsBtnTitle');
    el.btnCloseSettings?.setAttribute('aria-label', t('ariaCloseModal'));
    const importLabel = document.querySelector('label[for="inputImportExcel"]');
    if (importLabel) importLabel.title = t('importXlsxTitle');
    const autoDlLabel = el.chkAutoDownload.closest('label');
    if (autoDlLabel) autoDlLabel.title = t('autoDlTitle');
    renderJournalPrompt();
    updateReminderButtonUI();
    updateNextPrayerBanner();
    updateQazaBacklogBadge();
    if (el.habitTemplatesDrawer && !el.habitTemplatesDrawer.classList.contains('hidden')) {
      renderHabitTemplates();
    }
    if (el.btnToggleBulkHabits) {
      el.btnToggleBulkHabits.textContent = t(bulkSelectMode ? 'btnBulkDone' : 'btnBulkSelect');
      updateBulkBarCount();
    }
    if (!el.shortcutsModal.classList.contains('hidden')) renderShortcutsModal();
    updateNetworkStatus();
  }

  function renderJournalPrompt() {
    const prompts = I18N[getLang()].journalPrompts || I18N.en.journalPrompts;
    const idx = ((promptIndex % prompts.length) + prompts.length) % prompts.length;
    el.journalPromptText.textContent = prompts[idx] || '';
    if (el.journalPromptCounter) {
      el.journalPromptCounter.textContent = `${idx + 1}/${prompts.length}`;
    }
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
    el.btnOpenAddHabit?.setAttribute('aria-expanded', 'false');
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
  let notesSaveClearTimer = null;
  function setNotesSaveState(target, mode) {
    const node = target === 'salah' ? el.salahSaveStatus : el.journalSaveStatus;
    if (!node) return;
    node.classList.remove('is-saving', 'is-saved');
    if (mode === 'saving') {
      node.textContent = t('savingIndicator');
      node.classList.add('is-saving');
    } else if (mode === 'saved') {
      node.textContent = t('savedIndicator');
      node.classList.add('is-saved');
      clearTimeout(notesSaveClearTimer);
      notesSaveClearTimer = setTimeout(() => {
        if (el.salahSaveStatus?.classList.contains('is-saved')) el.salahSaveStatus.textContent = '';
        if (el.journalSaveStatus?.classList.contains('is-saved')) el.journalSaveStatus.textContent = '';
      }, 2500);
    } else {
      node.textContent = '';
    }
  }

  function updateCharCount(countEl, len, max) {
    if (!countEl) return;
    countEl.textContent = `${len}/${max}`;
    countEl.classList.toggle('near-limit', len >= Math.floor(max * 0.9));
  }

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
      if (el.salahSaveStatus?.classList.contains('is-saving')) setNotesSaveState('salah', 'saved');
      if (el.journalSaveStatus?.classList.contains('is-saving')) setNotesSaveState('journal', 'saved');
    }, 600);
  }

  function flushPendingSync() {
    if (!pendingSync) return;
    clearTimeout(syncDebounceTimer);
    pendingSync = false;
    saveStateLocal();
    renderSummaryStrip();
    syncToExcelIfConfigured();
    if (el.salahSaveStatus?.classList.contains('is-saving')) setNotesSaveState('salah', 'saved');
    if (el.journalSaveStatus?.classList.contains('is-saving')) setNotesSaveState('journal', 'saved');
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
      enableRovingTabindex(pills, '.status-btn');
      el.salahList.appendChild(row);
    });

    el.chkSunnah.checked = Boolean(day.salah.sunnah);
    el.chkWitr.checked = Boolean(day.salah.witr);
    el.chkTahajjud.checked = Boolean(day.salah.tahajjud);
    el.chkDuha.checked = Boolean(day.salah.duha);
    updateNaflSummary(day.salah);
    el.salahNotes.value = day.salah.notes || '';
    updateCharCount(el.salahNotesCount, (day.salah.notes || '').length, 200);

    const jCount = PRAYERS.filter(p => day.salah[p.key] === 'Jamaah').length;
    const tCount = PRAYERS.filter(p => day.salah[p.key] === 'On Time').length;
    const qCount = PRAYERS.filter(p => day.salah[p.key] === 'Qada').length;
    el.salahBreakdownPill.textContent = `J:${jCount} • T:${tCount} • Q:${qCount}`;
    updateQazaBacklogBadge();

    const completedCount = countSalahCompleted(day.salah);
    el.salahDayBadge.textContent = `${Math.round((completedCount / 5) * 100)}%`;
  }

  function initNaflCollapse() {
    try {
      const collapsed = localStorage.getItem('mc_nafl_collapsed') === '1';
      el.btnToggleNafl.setAttribute('aria-expanded', collapsed ? 'false' : 'true');
      el.naflGridWrap.classList.toggle('hidden', collapsed);
    } catch {}
  }

  function updateNaflSummary(salah) {
    if (!el.naflCountBadge) return;
    const done = ['sunnah', 'witr', 'tahajjud', 'duha'].filter(k => Boolean(salah?.[k])).length;
    el.naflCountBadge.textContent = `${done}/4`;
  }

  function updateQazaBacklogBadge() {
    if (!el.qazaBacklogBadge) return;
    const datesDesc = Object.keys(state.days).filter(isValidISODate).sort().reverse();
    let missedTotal = 0;
    let latestMissedDate = '';
    datesDesc.forEach(d => {
      const s = state.days[d]?.salah;
      if (!s) return;
      PRAYERS.forEach(p => {
        if (s[p.key] === 'Missed') {
          missedTotal++;
          if (!latestMissedDate) latestMissedDate = d;
        }
      });
    });
    if (missedTotal > 0) {
      el.qazaBacklogBadge.textContent = formatMsg('qazaBacklogLabel', { n: missedTotal });
      el.qazaBacklogBadge.title = formatMsg('qazaBacklogTitle', { date: latestMissedDate });
      el.qazaBacklogBadge.dataset.targetDate = latestMissedDate;
      el.qazaBacklogBadge.classList.remove('hidden');
    } else {
      el.qazaBacklogBadge.classList.add('hidden');
      el.qazaBacklogBadge.dataset.targetDate = '';
    }
  }

  const DEFAULT_PRAYER_TIMES = {
    Fajr: '05:00',
    Dhuhr: '12:15',
    Asr: '15:45',
    Maghrib: '17:30',
    Isha: '19:00'
  };

  function loadPrayerTimes() {
    try {
      const raw = localStorage.getItem('mc_prayer_times');
      if (raw) {
        const parsed = JSON.parse(raw);
        return { ...DEFAULT_PRAYER_TIMES, ...parsed };
      }
    } catch {}
    return { ...DEFAULT_PRAYER_TIMES };
  }

  function savePrayerTimes(times) {
    try { localStorage.setItem('mc_prayer_times', JSON.stringify(times)); } catch {}
  }

  function renderPrayerTimesInputs() {
    if (!el.prayerTimesGrid) return;
    const times = loadPrayerTimes();
    el.prayerTimesGrid.querySelectorAll('input[data-prayer-time]').forEach(inp => {
      const key = inp.dataset.prayerTime;
      if (times[key]) inp.value = times[key];
    });
  }

  function updateReminderButtonUI() {
    if (!el.btnTogglePrayerReminder) return;
    const isOn = localStorage.getItem('mc_prayer_reminders') === '1'
      && ('Notification' in window)
      && Notification.permission === 'granted';
    el.btnTogglePrayerReminder.textContent = t(isOn ? 'btnRemindersOn' : 'btnRemindersOff');
    el.btnTogglePrayerReminder.setAttribute('aria-pressed', isOn ? 'true' : 'false');
  }

  function updateNextPrayerBanner() {
    if (!el.nextPrayerText) return;
    const times = loadPrayerTimes();
    const now = new Date();
    const nowMins = now.getHours() * 60 + now.getMinutes();

    let nextKey = 'Fajr';
    let nextTime = times.Fajr || '05:00';
    let diffMins = null;

    for (const p of PRAYERS) {
      const timeStr = times[p.key] || DEFAULT_PRAYER_TIMES[p.key];
      const [hh, mm] = timeStr.split(':').map(Number);
      const mins = hh * 60 + mm;
      if (mins > nowMins) {
        nextKey = p.key;
        nextTime = timeStr;
        diffMins = mins - nowMins;
        break;
      }
    }
    if (diffMins === null) {
      const [hh, mm] = (times.Fajr || DEFAULT_PRAYER_TIMES.Fajr).split(':').map(Number);
      diffMins = (24 * 60 - nowMins) + (hh * 60 + mm);
    }

    const hrs = Math.floor(diffMins / 60);
    const mins = diffMins % 60;
    const remStr = hrs > 0 ? `${hrs}h ${mins}m` : `${mins}m`;
    const prayerName = I18N[getLang()].prayers[nextKey] || nextKey;
    el.nextPrayerText.textContent = formatMsg('nextPrayerFormat', {
      prayer: prayerName,
      time: nextTime,
      rem: remStr
    });
  }

  function checkPrayerReminderNotification() {
    if (localStorage.getItem('mc_prayer_reminders') !== '1') return;
    if (!('Notification' in window) || Notification.permission !== 'granted') return;
    const times = loadPrayerTimes();
    const now = new Date();
    const hhmm = `${String(now.getHours()).padStart(2, '0')}:${String(now.getMinutes()).padStart(2, '0')}`;
    const today = getTodayISO();

    PRAYERS.forEach(p => {
      if (times[p.key] === hhmm) {
        const sentKey = `mc_notified_${today}_${p.key}`;
        if (!sessionStorage.getItem(sentKey)) {
          sessionStorage.setItem(sentKey, '1');
          const prayerName = I18N[getLang()].prayers[p.key] || p.key;
          try {
            new Notification(formatMsg('prayerReminderTitle', { prayer: prayerName }), {
              body: formatMsg('prayerReminderBody', { prayer: prayerName, time: hhmm }),
              icon: 'icons/icon-192.png'
            });
          } catch {}
        }
      }
    });
  }

  let prayerTimerInterval = null;
  function initPrayerTimesFeature() {
    renderPrayerTimesInputs();
    updateReminderButtonUI();
    updateNextPrayerBanner();
    clearInterval(prayerTimerInterval);
    prayerTimerInterval = setInterval(() => {
      updateNextPrayerBanner();
      checkPrayerReminderNotification();
    }, 30000);
  }

  const HABIT_TEMPLATES = [
    { id: 'tpl_adhkar', en: 'Morning & Evening Adhkar', bn: 'সকাল-সন্ধ্যার যিকির', category: 'Spiritual', target: '2x daily', schedule: 'daily' },
    { id: 'tpl_mulk', en: 'Surah Al-Mulk before sleep', bn: 'ঘুমানোর আগে সূরা মুলক', category: 'Spiritual', target: '1x daily', schedule: 'daily' },
    { id: 'tpl_istighfar', en: 'Istighfar 100x', bn: 'ইস্তিগফার ১০০ বার', category: 'Spiritual', target: '100 count', schedule: 'daily' },
    { id: 'tpl_kahf', en: 'Surah Al-Kahf', bn: 'সূরা কাহফ তিলাওয়াত', category: 'Spiritual', target: '1x Friday', schedule: 'friday' },
    { id: 'tpl_fast', en: 'Sunnah Fasting (Mon/Thu)', bn: 'সুন্নাহ রোযা (সোম/বৃহঃ)', category: 'Spiritual', target: '1 day', schedule: 'mon_thu' },
    { id: 'tpl_walk', en: 'Brisk Walk / Exercise', bn: 'হাঁটা / ব্যায়াম', category: 'Health', target: '30 min', schedule: 'daily' },
    { id: 'tpl_water', en: 'Drink 8 Glasses Water', bn: '৮ গ্লাস পানি পান', category: 'Health', target: '8 glasses', schedule: 'daily' },
    { id: 'tpl_charity', en: 'Daily Sadaqah / Kindness', bn: 'দৈনিক সাদাকাহ / নেক কাজ', category: 'Character', target: '1 act', schedule: 'daily' }
  ];

  function renderHabitTemplates() {
    if (!el.habitTemplatesGrid) return;
    const lang = getLang();
    el.habitTemplatesGrid.innerHTML = '';
    HABIT_TEMPLATES.forEach(tpl => {
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'template-chip';
      const label = lang === 'bn' ? tpl.bn : tpl.en;
      btn.textContent = `+ ${label}`;
      btn.addEventListener('click', () => {
        const newHabit = {
          id: 'h_' + Date.now() + '_' + Math.floor(Math.random() * 100),
          name: label,
          category: tpl.category,
          target: tpl.target,
          schedule: tpl.schedule,
          customized: true
        };
        state.habits.push(newHabit);
        commitEntry();
        renderHabits();
        showToast(t('toastAddedHabit').replace('{name}', label));
      });
      el.habitTemplatesGrid.appendChild(btn);
    });
  }

  function updateBulkBarCount() {
    if (el.bulkSelectedCount) {
      el.bulkSelectedCount.textContent = formatMsg('bulkSelectedCount', { n: bulkSelectedHabitIds.size });
    }
  }

  function isHabitScheduledForDate(habit, dateStr) {
    const sched = habit?.schedule || 'daily';
    if (sched === 'daily') return true;
    const [y, m, d] = dateStr.split('-').map(Number);
    const dow = new Date(y, m - 1, d).getDay(); // 0=Sun, 1=Mon ... 5=Fri
    if (sched === 'mon_thu') return dow === 1 || dow === 4;
    if (sched === 'friday') return dow === 5;
    if (sched === 'weekdays') return dow >= 0 && dow <= 4; // Sun-Thu / weekdays
    return true;
  }

  function getScheduleLabel(sched) {
    if (sched === 'mon_thu') return t('schedMonThu');
    if (sched === 'friday') return t('schedFriday');
    if (sched === 'weekdays') return t('schedWeekdays');
    return '';
  }

  function parseNumericTarget(targetStr) {
    const m = String(targetStr || '').match(/(\d+)/);
    return m ? parseInt(m[1], 10) : 0;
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
    const sevenDays = [];
    for (let i = 6; i >= 0; i--) {
      sevenDays.push(shiftDate(selectedDate, -i));
    }

    filteredHabits.forEach(habit => {
      const entry = day.habits[habit.id] || { completed: false, value: '' };
      const isScheduled = isHabitScheduledForDate(habit, selectedDate);
      const item = document.createElement('div');
      item.className = 'habit-item' + (entry.completed ? ' completed' : '') + (!isScheduled ? ' unscheduled-today' : '');
      item.draggable = !bulkSelectMode;
      item.dataset.habitId = habit.id;

      item.addEventListener('dragstart', (e) => {
        draggedHabitId = habit.id;
        item.classList.add('dragging');
        if (e.dataTransfer) e.dataTransfer.effectAllowed = 'move';
      });
      item.addEventListener('dragend', () => {
        draggedHabitId = null;
        item.classList.remove('dragging');
      });
      item.addEventListener('dragover', (e) => {
        if (!draggedHabitId || draggedHabitId === habit.id) return;
        e.preventDefault();
      });
      item.addEventListener('drop', (e) => {
        e.preventDefault();
        if (!draggedHabitId || draggedHabitId === habit.id) return;
        const fromIdx = state.habits.findIndex(h => h.id === draggedHabitId);
        const toIdx = state.habits.findIndex(h => h.id === habit.id);
        if (fromIdx >= 0 && toIdx >= 0) {
          const [moved] = state.habits.splice(fromIdx, 1);
          state.habits.splice(toIdx, 0, moved);
          draggedHabitId = null;
          renderHabits();
          commitEntry();
        }
      });

      const infoObj = getHabitDisplayInfo(habit);
      const doneTotal = allDates.filter(d => state.days[d]?.habits?.[habit.id]?.completed).length;
      const curStreak = getHabitStreak(habit.id);
      const isDefault = DEFAULT_HABITS.some(dh => dh.id === habit.id) && !habit.customized;
      const hasNote = Boolean(entry.value && String(entry.value).trim());
      const schedLabel = getScheduleLabel(habit.schedule);

      const left = document.createElement('div');
      left.className = 'habit-left';

      if (bulkSelectMode) {
        const bulkCb = document.createElement('input');
        bulkCb.type = 'checkbox';
        bulkCb.className = 'habit-bulk-cb';
        bulkCb.checked = bulkSelectedHabitIds.has(habit.id);
        bulkCb.addEventListener('change', () => {
          if (bulkCb.checked) bulkSelectedHabitIds.add(habit.id);
          else bulkSelectedHabitIds.delete(habit.id);
          updateBulkBarCount();
        });
        left.appendChild(bulkCb);
      } else {
        const dragHandle = document.createElement('span');
        dragHandle.className = 'habit-drag-handle';
        dragHandle.title = t('dragHandleTitle');
        dragHandle.textContent = '⋮⋮';
        left.appendChild(dragHandle);
      }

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

      const dotsHtml = sevenDays.map((dStr, idx) => {
        const isDone = Boolean(state.days[dStr]?.habits?.[habit.id]?.completed);
        return `<span class="habit-dot${isDone ? ' done' : ''}${idx === 6 ? ' today' : ''}" title="${dStr}"></span>`;
      }).join('');

      const info = document.createElement('div');
      info.className = 'habit-info';
      info.innerHTML = `
        <span class="habit-title">${escapeHtml(infoObj.name)}</span>
        <div class="habit-meta">
          <span class="cat-badge">${escapeHtml(infoObj.cat)}</span>
          <span class="habit-custom-badge">${isDefault ? t('defaultBadge') : t('customBadge')}</span>
          ${schedLabel ? `<span class="habit-sched-badge">${escapeHtml(schedLabel)}</span>` : ''}
          ${!isScheduled ? `<span class="habit-sched-badge">${escapeHtml(t('optionalTodayBadge'))}</span>` : ''}
          <span>${t('targetPrefix')} ${escapeHtml(infoObj.target)}</span>
          <span class="habit-streak-badge">${doneTotal}d${curStreak > 0 ? ` • 🔥${curStreak}d` : ''}</span>
          ${hasNote ? `<span class="habit-note-badge">${t('hasNoteBadge')}</span>` : ''}
        </div>
        <div class="habit-dots-row" aria-hidden="true">${dotsHtml}</div>
      `;

      left.appendChild(cb);
      left.appendChild(info);

      const right = document.createElement('div');
      right.className = 'habit-right';

      const numTarget = parseNumericTarget(infoObj.target);
      if (numTarget > 1) {
        const curNumMatch = String(entry.value || '').match(/^(\d+)/);
        const curNum = curNumMatch ? parseInt(curNumMatch[1], 10) : (entry.completed ? numTarget : 0);
        const stepper = document.createElement('div');
        stepper.className = 'habit-stepper';
        const minusBtn = document.createElement('button');
        minusBtn.type = 'button';
        minusBtn.className = 'stepper-btn';
        minusBtn.textContent = '−';
        const valSpan = document.createElement('span');
        valSpan.className = 'stepper-val';
        valSpan.textContent = `${curNum}/${numTarget}`;
        const plusBtn = document.createElement('button');
        plusBtn.type = 'button';
        plusBtn.className = 'stepper-btn';
        plusBtn.textContent = '+';

        const applyStep = (nextVal) => {
          const clamped = Math.max(0, nextVal);
          const writeDay = getDayRecord(selectedDate);
          writeDay.habits[habit.id] = {
            completed: clamped >= numTarget,
            value: `${clamped}/${numTarget}`
          };
          renderHabits();
          commitEntry();
        };
        minusBtn.addEventListener('click', () => applyStep(curNum - 1));
        plusBtn.addEventListener('click', () => applyStep(curNum + 1));
        stepper.appendChild(minusBtn);
        stepper.appendChild(valSpan);
        stepper.appendChild(plusBtn);
        right.appendChild(stepper);
      }

      const valInput = document.createElement('input');
      valInput.type = 'text';
      valInput.className = 'habit-val-input';
      valInput.maxLength = 100;
      valInput.placeholder = t('qtyPlaceholder');
      valInput.value = entry.value || '';
      valInput.addEventListener('input', () => {
        const writeDay = getDayRecord(selectedDate);
        writeDay.habits[habit.id] = { completed: cb.checked, value: valInput.value };
        const metaEl = info.querySelector('.habit-meta');
        if (metaEl) {
          let badge = metaEl.querySelector('.habit-note-badge');
          const hasText = Boolean(valInput.value.trim());
          if (hasText && !badge) {
            badge = document.createElement('span');
            badge.className = 'habit-note-badge';
            badge.textContent = t('hasNoteBadge');
            metaEl.appendChild(badge);
          } else if (!hasText && badge) {
            badge.remove();
          }
        }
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
        if (el.newHabitSchedule) el.newHabitSchedule.value = habit.schedule || 'daily';
        el.btnSubmitHabit.textContent = t('btnUpdateHabit');
        el.addHabitForm.classList.remove('hidden');
        el.btnOpenAddHabit?.setAttribute('aria-expanded', 'true');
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
      const visIdx = filteredHabits.findIndex(h => h.id === habit.id);
      const fullIdx = state.habits.findIndex(h => h.id === habit.id);
      upBtn.disabled = visIdx <= 0;
      upBtn.addEventListener('click', () => {
        if (visIdx <= 0) return;
        const prevFullIdx = state.habits.findIndex(h => h.id === filteredHabits[visIdx - 1].id);
        if (fullIdx < 0 || prevFullIdx < 0) return;
        [state.habits[prevFullIdx], state.habits[fullIdx]] = [state.habits[fullIdx], state.habits[prevFullIdx]];
        renderHabits();
        commitEntry();
      });

      const downBtn = document.createElement('button');
      downBtn.type = 'button';
      downBtn.className = 'btn-reorder-habit';
      downBtn.title = t('moveDownTitle');
      downBtn.innerHTML = '&#9660;';
      downBtn.disabled = visIdx < 0 || visIdx >= filteredHabits.length - 1;
      downBtn.addEventListener('click', () => {
        if (visIdx < 0 || visIdx >= filteredHabits.length - 1) return;
        const nextFullIdx = state.habits.findIndex(h => h.id === filteredHabits[visIdx + 1].id);
        if (fullIdx < 0 || nextFullIdx < 0) return;
        [state.habits[fullIdx], state.habits[nextFullIdx]] = [state.habits[nextFullIdx], state.habits[fullIdx]];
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
    updateCharCount(el.gratitudeCount, (day.journal.gratitude || '').length, 500);
    updateCharCount(el.reflectionCount, (day.journal.reflection || '').length, 500);
    updateCharCount(el.duaCount, (day.journal.dua || '').length, 500);
    renderJournalPrompt();
  }

  function renderSummaryStrip() {
    const day = peekDayRecord(selectedDate);
    const activeHabits = getActiveHabits();
    const scheduledHabits = activeHabits.filter(h => isHabitScheduledForDate(h, selectedDate) || day.habits[h.id]?.completed);
    const salahDone = countSalahCompleted(day.salah);
    const habitsDone = scheduledHabits.filter(h => day.habits[h.id]?.completed).length;

    el.todaySalahScore.textContent = `${salahDone} / 5`;
    el.todayHabitsScore.textContent = `${habitsDone} / ${scheduledHabits.length}`;
    el.todaySalahBar.style.width = `${Math.round((salahDone / 5) * 100)}%`;
    el.todayHabitsBar.style.width = scheduledHabits.length ? `${Math.round((habitsDone / scheduledHabits.length) * 100)}%` : '0%';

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
    const todayStr = getTodayISO();
    const allSortedDates = Object.keys(state.days).filter(isValidISODate).sort();
    const dates = analyticsScopeDays === 'all'
      ? allSortedDates
      : allSortedDates.filter(d => d >= shiftDate(todayStr, -(parseInt(analyticsScopeDays, 10) - 1)));
    if (el.printReportDate) {
      el.printReportDate.textContent = todayStr;
    }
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
      rangeDates.push(shiftDate(todayStr, -i));
    }

    let html = `<table class="heatmap-table"><thead><tr><th>${t('prayerCol')}</th>`;
    rangeDates.forEach(d => {
      const isTodayCls = d === todayStr ? ' is-today' : '';
      html += `<th><button type="button" class="heatmap-date-btn${isTodayCls}" data-jump-date="${d}" title="${d}">${d.slice(5)}</button></th>`;
    });
    html += `</tr></thead><tbody>`;

    const statusKeyMap = {
      'Jamaah': 'statusJamaah',
      'On Time': 'statusOnTime',
      'Qada': 'statusQada',
      'Missed': 'statusMissed',
      'Not Logged': 'statusNotLogged'
    };

    PRAYERS.forEach(p => {
      const prayerLabel = I18N[getLang()].prayers[p.key] || p.key;
      html += `<tr><td>${prayerLabel}</td>`;
      rangeDates.forEach(d => {
        const status = state.days[d]?.salah?.[p.key] || 'Not Logged';
        const cls = status === 'On Time' ? 'OnTime' : status === 'Not Logged' ? 'None' : status;
        const abbr = status === 'Jamaah' ? 'J' : status === 'On Time' ? 'T' : status === 'Qada' ? 'Q' : status === 'Missed' ? 'M' : '–';
        const localizedStatus = t(statusKeyMap[status] || 'statusNotLogged');
        html += `<td><button type="button" class="heat-cell heat-${cls}" data-jump-date="${d}" title="${escapeHtml(`${d} ${prayerLabel}: ${localizedStatus}`)}">${abbr}</button></td>`;
      });
      html += `</tr>`;
    });
    html += `</tbody></table>`;
    el.salahHeatmap.innerHTML = html;

    el.salahHeatmap.querySelectorAll('[data-jump-date]').forEach(btn => {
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
        if (dObj.habits && Object.keys(dObj.habits).length > 0) {
          activeH.forEach(h => {
            hTotal++;
            if (dObj.habits[h.id]?.completed) hDone++;
          });
        }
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

    // Best & Weakest Prayer (I14)
    if (el.bestWeakestPrayerCard) {
      if (dates.length === 0) {
        el.bestWeakestPrayerCard.innerHTML = `<p class="card-desc">${t('noAnalyticsYet')}</p>`;
      } else {
        const prayerScores = PRAYERS.map(p => {
          let logged = 0, onTime = 0;
          dates.forEach(d => {
            const st = state.days[d]?.salah?.[p.key];
            if (st && st !== 'Not Logged') {
              logged++;
              if (st === 'On Time' || st === 'Jamaah') onTime++;
            }
          });
          return {
            key: p.key,
            label: I18N[getLang()].prayers[p.key] || p.key,
            logged,
            onTime,
            pct: logged ? Math.round((onTime / logged) * 100) : 0
          };
        }).filter(x => x.logged > 0);

        if (prayerScores.length === 0) {
          el.bestWeakestPrayerCard.innerHTML = `<p class="card-desc">${t('noAnalyticsYet')}</p>`;
        } else {
          const sorted = [...prayerScores].sort((a, b) => b.pct - a.pct);
          const bestP = sorted[0];
          const weakP = sorted[sorted.length - 1];
          el.bestWeakestPrayerCard.innerHTML = `
            <div class="bw-box best">
              <span class="bw-tag">${t('bestPrayerTag')}</span>
              <span class="bw-prayer">${escapeHtml(bestP.label)}</span>
              <span class="bw-stat">${bestP.pct}% (${bestP.onTime}/${bestP.logged})</span>
            </div>
            <div class="bw-box weakest">
              <span class="bw-tag">${t('weakestPrayerTag')}</span>
              <span class="bw-prayer">${escapeHtml(weakP.label)}</span>
              <span class="bw-stat">${weakP.pct}% (${weakP.onTime}/${weakP.logged})</span>
            </div>
          `;
        }
      }
    }

    // Mood vs Salah Correlation (I15)
    if (el.moodCorrelationList) {
      const moodTotals = {};
      dates.forEach(d => {
        const m = state.days[d]?.journal?.mood;
        if (!m) return;
        if (!moodTotals[m]) moodTotals[m] = { days: 0, salahSum: 0 };
        moodTotals[m].days++;
        moodTotals[m].salahSum += countSalahCompleted(state.days[d].salah || {});
      });
      const entries = Object.entries(moodTotals);
      if (entries.length === 0) {
        el.moodCorrelationList.innerHTML = `<p class="card-desc">${t('noAnalyticsYet')}</p>`;
      } else {
        el.moodCorrelationList.innerHTML = '';
        entries.sort((a, b) => (b[1].salahSum / b[1].days) - (a[1].salahSum / a[1].days)).forEach(([mood, stats]) => {
          const avg = (stats.salahSum / stats.days).toFixed(1);
          const pct = Math.round(((stats.salahSum / stats.days) / 5) * 100);
          const label = t(`mood${mood}`) || mood;
          const row = document.createElement('div');
          row.className = 'habit-bar-row';
          row.innerHTML = `
            <div class="habit-bar-head"><span>${escapeHtml(label)} (${stats.days}d)</span><span>${formatMsg('avgSalahOutOf5', { avg })}</span></div>
            <div class="progress-track"><div class="progress-fill" style="width:${pct}%"></div></div>
          `;
          el.moodCorrelationList.appendChild(row);
        });
      }
    }

    // 30-Day Goal Challenge (I18)
    if (el.challengeBody && el.challengeTypeSelect) {
      let chalType = 'ontime5';
      try {
        const saved = localStorage.getItem('mc_challenge_type');
        if (saved) {
          chalType = saved;
          el.challengeTypeSelect.value = saved;
        } else {
          chalType = el.challengeTypeSelect.value;
        }
      } catch {}
      let chalDone = 0;
      for (let i = 29; i >= 0; i--) {
        const dStr = shiftDate(todayStr, -i);
        const s = state.days[dStr]?.salah;
        if (!s) continue;
        if (chalType === 'ontime5' && isFullSalahOnTimeDay(s)) chalDone++;
        else if (chalType === 'fajr_jamaah' && s.Fajr === 'Jamaah') chalDone++;
        else if (chalType === 'all_prayers' && countSalahCompleted(s) === 5) chalDone++;
      }
      const chalPct = Math.round((chalDone / 30) * 100);
      const left = Math.max(0, 30 - chalDone);
      const badgeText = left === 0 ? t('challengeMilestoneDone') : formatMsg('challengeMilestoneGo', { left });
      el.challengeBody.innerHTML = `
        <div class="challenge-top">
          <span>${formatMsg('challengeProgress', { done: chalDone, pct: chalPct })}</span>
          <span class="challenge-milestone">${escapeHtml(badgeText)}</span>
        </div>
        <div class="progress-track"><div class="progress-fill" style="width:${chalPct}%"></div></div>
      `;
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
    const totalHabitLogged = habitRows.length;
    const habitSummaryRows = state.habits.map(h => {
      const done = dates.filter(d => state.days[d]?.habits?.[h.id]?.completed).length;
      const pct = dates.length ? Math.round((done / dates.length) * 100) : 0;
      return {
        Habit_ID: h.id,
        Habit_Name: safeCell(h.name),
        Category: h.category,
        Target: safeCell(h.target),
        Days_Completed: done,
        Logged_Days: dates.length,
        Completion_Rate: `${pct}%`,
        Status: h.archived ? 'Archived' : 'Active'
      };
    });

    const summaryRows = [
      { Metric: 'Total Days Logged', Value: dates.length },
      { Metric: 'Current Salah Streak (Days)', Value: streaks.current },
      { Metric: 'Best Salah Streak (Days)', Value: streaks.best },
      { Metric: 'Active Habits Tracked', Value: getActiveHabits().length },
      { Metric: 'Total Habit Entries', Value: totalHabitLogged },
      { Metric: 'Last Updated', Value: new Date().toLocaleString() }
    ];

    return {
      Salah_Log: salahRows,
      Personal_Improvement: habitRows,
      Daily_Journal: journalRows,
      Habit_Summary: habitSummaryRows,
      Summary: summaryRows
    };
  }

  function renderSyncDetailsPopover() {
    if (!el.syncDetailsPopover) return;
    const sheets = buildSheetRows(false);
    const syncTime = state.lastSyncedAt ? new Date(state.lastSyncedAt).toLocaleString() : t('localOnly');
    const fileLabel = linkedFileHandleName || t('localOnly');
    el.syncDetailsPopover.innerHTML = `
      <span><strong>${t('syncDetailFile')}:</strong> ${escapeHtml(fileLabel)}</span>
      <span><strong>${t('syncDetailTime')}:</strong> ${escapeHtml(syncTime)}</span>
      <span><strong>${t('syncDetailDays')}:</strong> ${sheets.Salah_Log.length}</span>
      <span><strong>${t('syncDetailHabits')}:</strong> ${sheets.Personal_Improvement.length}</span>
    `;
  }

  function getFilteredPreviewRows() {
    const sheets = buildSheetRows(false);
    let allRows = sheets[activeExcelSheet] || [];
    const fromD = el.excelDateFrom?.value || '';
    const toD = el.excelDateTo?.value || '';
    if (fromD || toD) {
      allRows = allRows.filter(r => {
        if (!r.Date) return true;
        if (fromD && r.Date < fromD) return false;
        if (toD && r.Date > toD) return false;
        return true;
      });
    }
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
    el.excelPageInfo.textContent = excelShowAll
      ? formatMsg('allRowsLabel', { n: rows.length })
      : t('pageLabel').replace('{p}', excelPage).replace('{total}', totalPages);
    el.btnShowAllRows.textContent = t(excelShowAll ? 'btnShowPaged' : 'btnShowAllRows');
    el.btnPrevPage.disabled = excelPage <= 1 || excelShowAll;
    el.btnNextPage.disabled = excelPage >= totalPages || excelShowAll;

    const allHeaders = Object.keys(rows[0]);
    if (el.excelColToggles) {
      el.excelColToggles.classList.remove('hidden');
      el.excelColToggles.innerHTML = '';
      allHeaders.forEach(h => {
        const lbl = document.createElement('label');
        lbl.className = 'col-toggle-chip';
        const cb = document.createElement('input');
        cb.type = 'checkbox';
        cb.checked = !hiddenPreviewCols.has(h);
        cb.addEventListener('change', () => {
          if (cb.checked) hiddenPreviewCols.delete(h);
          else if (allHeaders.filter(x => !hiddenPreviewCols.has(x)).length > 1) hiddenPreviewCols.add(h);
          else cb.checked = true;
          renderExcelPreview();
        });
        lbl.appendChild(cb);
        lbl.appendChild(document.createTextNode(h));
        el.excelColToggles.appendChild(lbl);
      });
    }

    const headers = allHeaders.filter(h => !hiddenPreviewCols.has(h));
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
    addSheet('Habit_Summary', sheets.Habit_Summary, ['Habit_ID', 'Habit_Name', 'Category', 'Target', 'Days_Completed', 'Logged_Days', 'Completion_Rate', 'Status']);
    addSheet('Summary', sheets.Summary, ['Metric', 'Value']);

    // Add live Excel formulas on Summary sheet (I23)
    const sumWs = wb.Sheets['Summary'];
    if (sumWs) {
      const nextRow = sheets.Summary.length + 2;
      sumWs[`A${nextRow}`] = { t: 's', v: 'Formula: Fajr Jamaah Count' };
      sumWs[`B${nextRow}`] = { t: 'n', f: 'COUNTIF(Salah_Log!B:B,"Jamaah")' };
      sumWs[`A${nextRow + 1}`] = { t: 's', v: 'Formula: Habits Completed (Yes)' };
      sumWs[`B${nextRow + 1}`] = { t: 'n', f: 'COUNTIF(Personal_Improvement!F:F,"Yes")' };
      sumWs['!ref'] = `A1:B${nextRow + 1}`;
    }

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
      state.habits = DEFAULT_HABITS.map(h => ({ ...h }));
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
        const incomingTarget = r.Target ? unsanitizeExcelCell(String(r.Target)).trim() : 'Daily';
        if (!existingHabit) {
          state.habits.push({
            id: hid,
            name: habitName,
            category: validCat,
            target: incomingTarget,
            customized: true,
            archived: false
          });
        } else {
          if (existingHabit.archived) existingHabit.archived = false;
          if (existingHabit.name !== habitName || existingHabit.category !== validCat || existingHabit.target !== incomingTarget) {
            existingHabit.name = habitName;
            existingHabit.category = validCat;
            existingHabit.target = incomingTarget;
            existingHabit.customized = true;
          }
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
      if (typeof window.XLSX !== 'undefined' && el.importPreviewModal && el.importPreviewBody) {
        const wb = window.XLSX.read(buf, { type: 'array' });
        const incomingDates = new Set();
        const incomingHabits = new Set();
        ['Salah_Log', 'Personal_Improvement', 'Daily_Journal'].forEach(sn => {
          if (!wb.Sheets[sn]) return;
          window.XLSX.utils.sheet_to_json(wb.Sheets[sn]).forEach(r => {
            const ds = parseExcelDate(r.Date);
            if (ds) incomingDates.add(ds);
            if (sn === 'Personal_Improvement' && r.Habit_Name) incomingHabits.add(String(r.Habit_Name).trim());
          });
        });
        let newDays = 0, updatedDays = 0;
        incomingDates.forEach(d => {
          if (state.days[d]) updatedDays++;
          else newDays++;
        });
        pendingImportBuf = buf;
        pendingImportName = file.name;
        const modeLabel = el.importModeSelect?.value === 'replace' ? t('importReplace') : t('importMerge');
        el.importPreviewBody.innerHTML = `
          <div class="import-diff-row"><span>${t('diffFile')}</span><strong>${escapeHtml(file.name)}</strong></div>
          <div class="import-diff-row"><span>${t('diffMode')}</span><strong>${escapeHtml(modeLabel)}</strong></div>
          <div class="import-diff-row"><span>${t('diffNewDays')}</span><strong>+${newDays}</strong></div>
          <div class="import-diff-row"><span>${t('diffOverwriteDays')}</span><strong>${updatedDays}</strong></div>
          <div class="import-diff-row"><span>${t('diffHabitsFound')}</span><strong>${incomingHabits.size}</strong></div>
        `;
        el.importPreviewModal.classList.remove('hidden');
      } else {
        await importWorkbookBuffer(buf, file.name, true);
      }
    } catch (err) {
      console.error('Import failed:', err);
      showToast(t('toastImportFailed'));
    } finally {
      e.target.value = '';
    }
  }

  function parseCsvText(text) {
    const rows = [];
    let row = [];
    let cur = '';
    let inQuotes = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (inQuotes) {
        if (ch === '"' && text[i + 1] === '"') { cur += '"'; i++; }
        else if (ch === '"') inQuotes = false;
        else cur += ch;
      } else {
        if (ch === '"') inQuotes = true;
        else if (ch === ',') { row.push(cur); cur = ''; }
        else if (ch === '\r' || ch === '\n') {
          if (ch === '\r' && text[i + 1] === '\n') i++;
          row.push(cur);
          if (row.some(c => c.length > 0)) rows.push(row);
          row = [];
          cur = '';
        } else cur += ch;
      }
    }
    row.push(cur);
    if (row.some(c => c.length > 0)) rows.push(row);
    if (rows.length < 2) return [];
    const headers = rows[0].map(h => h.trim());
    return rows.slice(1).map(vals => {
      const obj = {};
      headers.forEach((h, idx) => { obj[h] = vals[idx] ?? ''; });
      return obj;
    });
  }

  async function handleImportCsv(e) {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      const rows = parseCsvText(await file.text());
      if (rows.length === 0) throw new Error('Empty CSV');
      const VALID_SALAH_STATUSES = new Set([...PRAYER_STATUSES, 'Not Logged']);
      rows.forEach(r => {
        const dateStr = parseExcelDate(r.Date);
        if (!dateStr) return;
        const day = getDayRecord(dateStr);
        if ('Fajr' in r) {
          PRAYERS.forEach(p => {
            const v = String(r[p.key] ?? '').trim();
            if (VALID_SALAH_STATUSES.has(v)) day.salah[p.key] = v;
          });
          if ('Sunnah_Rawatib' in r) day.salah.sunnah = r.Sunnah_Rawatib === 'Yes';
          if ('Witr' in r) day.salah.witr = r.Witr === 'Yes';
          if ('Tahajjud' in r) day.salah.tahajjud = r.Tahajjud === 'Yes';
          if ('Duha' in r) day.salah.duha = r.Duha === 'Yes';
          if (r.Notes != null) day.salah.notes = unsanitizeExcelCell(String(r.Notes));
        } else if ('Habit_Name' in r) {
          const hName = unsanitizeExcelCell(String(r.Habit_Name)).trim();
          if (!hName) return;
          const hid = r.Habit_ID ? String(r.Habit_ID).trim() : `h_${hName.toLowerCase().replace(/[^a-z0-9]+/g, '_')}`;
          if (!state.habits.find(h => h.id === hid)) {
            state.habits.push({ id: hid, name: hName, category: CAT_KEY_MAP[r.Category] ? r.Category : 'Spiritual', target: r.Target || 'Daily', customized: true });
          }
          day.habits[hid] = { completed: r.Completed === 'Yes', value: unsanitizeExcelCell(String(r.Progress_Value ?? '')) };
        } else if ('Gratitude' in r || 'Reflection' in r) {
          if (r.Mood != null) day.journal.mood = unsanitizeExcelCell(String(r.Mood));
          if (r.Gratitude != null) day.journal.gratitude = unsanitizeExcelCell(String(r.Gratitude));
          if (r.Reflection != null) day.journal.reflection = unsanitizeExcelCell(String(r.Reflection));
          if (r.Dua_Focus != null) day.journal.dua = unsanitizeExcelCell(String(r.Dua_Focus));
        }
      });
      saveStateLocal();
      renderAll();
      await syncToExcelIfConfigured();
      showToast(formatMsg('toastImportedCsv', { file: file.name }));
    } catch (err) {
      console.error('CSV import failed:', err);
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

  async function deriveBackupKey(passphrase, salt) {
    const enc = new TextEncoder();
    const keyMat = await crypto.subtle.importKey('raw', enc.encode(passphrase), 'PBKDF2', false, ['deriveKey']);
    return crypto.subtle.deriveKey(
      { name: 'PBKDF2', salt, iterations: 100000, hash: 'SHA-256' },
      keyMat,
      { name: 'AES-GCM', length: 256 },
      false,
      ['encrypt', 'decrypt']
    );
  }

  async function handleEncryptedBackupJson() {
    if (!crypto?.subtle) {
      handleBackupJson();
      return;
    }
    const passphrase = window.prompt(t('promptEncryptPass'));
    if (!passphrase) return;
    try {
      const salt = crypto.getRandomValues(new Uint8Array(16));
      const iv = crypto.getRandomValues(new Uint8Array(12));
      const key = await deriveBackupKey(passphrase, salt);
      const cipher = await crypto.subtle.encrypt(
        { name: 'AES-GCM', iv },
        key,
        new TextEncoder().encode(JSON.stringify(state))
      );
      const toB64 = (arr) => btoa(String.fromCharCode(...new Uint8Array(arr)));
      const payload = {
        mcEncrypted: true,
        v: 1,
        salt: toB64(salt),
        iv: toB64(iv),
        data: toB64(cipher)
      };
      const blob = new Blob([JSON.stringify(payload, null, 2)], { type: 'application/json' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      a.href = url;
      a.download = `master-cottage-salah-encrypted-${getTodayISO()}.json`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 1000);
      showToast(t('toastEncryptedBackup'));
    } catch (err) {
      console.error('Encryption failed:', err);
      showToast(t('toastImportFailed'));
    }
  }

  async function handleRestoreJson(e) {
    const file = e.target.files?.[0];
    if (!file) return;
    try {
      let parsed = JSON.parse(await file.text());
      if (parsed && parsed.mcEncrypted === true) {
        const passphrase = window.prompt(t('promptDecryptPass'));
        if (!passphrase) return;
        try {
          const fromB64 = (s) => Uint8Array.from(atob(s), c => c.charCodeAt(0));
          const key = await deriveBackupKey(passphrase, fromB64(parsed.salt));
          const plainBuf = await crypto.subtle.decrypt({ name: 'AES-GCM', iv: fromB64(parsed.iv) }, key, fromB64(parsed.data));
          parsed = JSON.parse(new TextDecoder().decode(plainBuf));
        } catch {
          showToast(t('toastWrongPass'));
          return;
        }
      }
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
    selectedDate = getTodayISO();
    el.datePicker.value = selectedDate;
    activeHabitFilter = 'All';
    el.habitFilterPills?.querySelectorAll('.filter-pill').forEach(b => {
      b.classList.toggle('active', b.dataset.cat === 'All');
    });
    if (el.excelSearchInput) el.excelSearchInput.value = '';
    excelSortCol = null;
    excelPage = 1;
    excelShowAll = false;
    lastClearSnapshot = null;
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
      { name: 'Habit_Summary', rows: sheets.Habit_Summary, headers: ['Habit_ID', 'Habit_Name', 'Category', 'Target', 'Days_Completed', 'Logged_Days', 'Completion_Rate', 'Status'] },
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
        content: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-package.spreadsheetml.sheet.main+xml"/>${sheetDefs.map((_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-package.spreadsheetml.worksheet+xml"/>`).join('')}</Types>`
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