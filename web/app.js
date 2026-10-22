(() => {
  const $ = (id) => document.getElementById(id);

  const channel = new BroadcastChannel("temple-accounts");
  let blocked = false;
  channel.addEventListener("message", (ev) => {
    if (ev.data === "claim") channel.postMessage("busy");
    if (ev.data === "busy") {
      blocked = true;
      $("lock-screen").classList.remove("hidden");
      $("activate-screen").classList.add("hidden");
      $("setup-screen").classList.add("hidden");
      $("app").classList.add("hidden");
    }
  });
  channel.postMessage("claim");

  // Names may be typed as digits ("12345") or arrive as numbers: always treat them as text.
  const S = (v) => (v == null ? "" : String(v)).trim();

  let state = null;
  let meta = { nakshathras: [], paymentModes: [], frequencies: [] };
  let saveTimer = null;
  let dirty = false;
  const filters = {
    month: "", pooja: "", expense: "", year: "", yearPooja: "", yearExpense: "",
    day: "", dayPooja: "", dayExpense: "",
  };

  const NAME_ML = {
    "Ganapathi Homam": "ഗണപതിഹോമം",
    Archana: "അർച്ചന",
    "Other Archanas": "മറ്റ് അർച്ചനകൾ",
    Rakthapushpanjali: "രക്തപുഷ്പാഞ്ജലി",
    Neyvilakku: "നെയ്‌വിളക്ക്",
    Payasam: "പായസം",
    Kumkumarchana: "കുങ്കുമാർച്ചന",
    Muzhukappu: "മുഴുക്കാപ്പ്",
    "Viseshal Pooja": "വിശേഷാൽപൂജ",
    Milk: "പാൽ",
    Poojari: "പൂജാരി",
    Coconut: "തേങ്ങ",
    Misc: "ഇതരം",
    "New pooja": "പുതിയ പൂജ",
    "New expense": "പുതിയ ചെലവ്",
  };
  const NAME_ML_OLD = {
    "Ganapathi Homam": ["ഗണപതി ഹോമം"],
    "Viseshal Pooja": ["വിശേഷാൽ പൂജ"],
    Misc: ["മറ്റുള്ളവ"],
  };
  const EN_FROM_ML = Object.fromEntries(Object.entries(NAME_ML).map(([en, ml]) => [ml, en]));
  Object.keys(NAME_ML_OLD).forEach((en) => {
    NAME_ML_OLD[en].forEach((ml) => {
      EN_FROM_ML[ml] = en;
    });
  });
  const FREQ_ML = { one: "ഒറ്റത്തവണ", day: "ദിവസം", month: "മാസം", year: "വർഷം", duration: "കാലയളവ്" };
  const PAY_ML = { Cash: "പണം", Bank: "ബാങ്ക്", UPI: "യു.പി.ഐ.", Cheque: "ചെക്ക്" };
  const NAKSH_ML = {
    Aswathi: "അശ്വതി", Bharani: "ഭരണി", Karthika: "കാർത്തിക", Rohini: "രോഹിണി",
    Makayiram: "മകയിരം", Thiruvathira: "തിരുവാതിര", Punartham: "പുണർതം",
    Pooyam: "പൂയം", Aayilyam: "ആയില്യം", Makam: "മകം", Pooram: "പൂരം",
    Uthram: "ഉത്രം", Atham: "അത്തം", Chithira: "ചിത്തിര", Chothi: "ചോതി",
    Vishakham: "വിശാഖം", Anizham: "അനിഴം", Thriketta: "തൃക്കേട്ട",
    Moolam: "മൂലം", Pooradam: "പൂരാടം", Uthradam: "ഉത്രാടം",
    Thiruvonam: "തിരുവോണം", Avittam: "അവിട്ടം", Chatayam: "ചതയം",
    Pooruruttathi: "പൂരുരുട്ടാതി", Uthrattathi: "ഉത്രട്ടാതി", Revathi: "രേവതി",
  };
  const MONTH_ML = ["ജനുവരി", "ഫെബ്രുവരി", "മാർച്ച്", "ഏപ്രിൽ", "മേയ്", "ജൂൺ", "ജൂലൈ", "ഓഗസ്റ്റ്", "സെപ്റ്റംബർ", "ഒക്ടോബർ", "നവംബർ", "ഡിസംബർ"];
  const I18N = {
    en: {
      alreadyOpen: "Already open",
      alreadyOpenBody: "Temple Accounts is already open in another tab. Close that tab to use this one.",
      templeName: "Temple Accounts",
      accountsFy: "Accounts 2026–27",
      activateTitle: "Activate",
      activateBody: "Copy this device ID and paste it on the website under My licences. Paste the licence key you receive below. The key works only on this computer.",
      deviceId: "Device ID",
      activationKey: "Licence key",
      unlock: "Activate",
      activateBad: "This licence key could not be used.",
      copyId: "Copy ID",
      copiedId: "Copied",
      buyLicence: "Buy a licence",
      openLic: "Open .lic file",
      licenceBtn: "Licence",
      licenceActive: "Licensed",
      licenceIdLabel: "Licence ID",
      licenceIssued: "issued",
      licenceNotConfigured: "Licence keys are not configured in this build.",
      noExcelYet: "No Excel file yet. Create a new one, or use an existing Temple Accounts workbook.",
      createExcel: "Create new Excel",
      useExisting: "Use existing Excel",
      language: "Language",
      openingCash: "Opening cash",
      openingBank: "Opening bank",
      dateFrom: "From",
      dateTo: "To",
      editTitle: "Double-click to edit",
      save: "Save",
      export: "Export",
      backup: "Backup",
      openAnother: "Open",
      quit: "Quit",
      tabPoojas: "Poojas",
      tabItems: "Expense items",
      tabOrders: "Orders",
      tabExpenses: "Expenses",
      tabDonations: "Donations",
      tabDonationTypes: "Donation types",
      addDonationType: "+ Add donation type",
      newDonationType: "New donation type",
      colDonationType: "Donation type",
      donationTypeHasDonations: "This donation type has donations. Remove those first.",
      addDonation: "+ Add donation",
      donationWord: "donations",
      donationWord1: "donation",
      donationLabel: "Donation",
      colOptional: "(optional)",
      tabPivots: "Pivots",
      addPooja: "+ Add pooja",
      addItem: "+ Add item",
      addOrder: "+ Add order",
      addExpense: "+ Add expense",
      colName: "Name",
      colFrequency: "Frequency",
      colPrice: "Price",
      colVariable: "Variable",
      colDuplicates: "Duplicates allowed",
      colDate: "Date",
      colPooja: "Pooja",
      colPeriod: "Period",
      colNakshathra: "Nakshathra",
      colPayment: "Payment",
      colRef: "Ref (optional)",
      colExpense: "Expense",
      colPerson: "Person",
      colRemarks: "Remarks",
      colMonth: "Month",
      colYear: "Year",
      colCount: "Count",
      colAmount: "Amount",
      daily: "Daily",
      monthly: "Monthly",
      yearly: "Yearly",
      colDay: "Day",
      colReceipt: "Receipt",
      noDays: "No orders or expenses in this period.",
      prevDay: "Previous day",
      nextDay: "Next day",
      income: "Income",
      expenses: "Expenses",
      saved: "Saved",
      saving: "Saving…",
      notSaved: "Not saved",
      periodClash: "This pooja is already booked for that period. Change the date or pooja.",
      delete: "Delete",
      all: "All",
      noMatches: "No matches",
      noRows: "No rows",
      opening: "Opening",
      closing: "Closing",
      cash: "Cash",
      bank: "Bank",
      fyLine: "{range}",
      poojaHasOrders: "This pooja has orders. Remove those first.",
      itemHasExpenses: "This item has expenses. Remove those first.",
      excelSaved: "Excel saved.",
      exported: "Exported from current data.",
      backupSaved: "Backup saved: {file}",
      openConfirm: "Replace current data with this Excel?",
      loadedExcel: "Loaded Excel.",
      loadedFromExcel: "Loaded changes from Excel.",
      quitMsg: "Temple Accounts has stopped. You can close this tab.",
      yearPh: "Year",
      oneTimeHint: "Not used for one-time poojas",
      english: "English",
      malayalam: "മലയാളം",
      newPooja: "New pooja",
      newExpense: "New expense",
      total: "Total",
      startTitle: "Start",
      startBody: "Check these details, change anything that is wrong, then continue. You can edit them later from the header.",
      startTemple: "Temple name",
      startContinue: "Continue",
      startNeedFrom: "Choose the start date.",
      startBadTo: "The end date cannot be before the start date.",
      closingCash: "Closing cash",
      closingBank: "Closing bank",
      duplicate: "Duplicate row",
      addDailyOnly: "Adding entries is only available in the Daily view.",
      orderWord: "orders",
      orderWord1: "order",
      expenseWord: "expenses",
      expenseWord1: "expense",
      showMore: "Show {n} more ({left} left)",
      today: "Today",
      allPeriod: "Whole period",
      exporting: "Exporting… please wait",
      combining: "Combining… please wait",
      combineData: "Combine Data",
      combineBody: "This combines a second Temple Accounts Excel file with the books open now: its orders and expenses are added to these. The two files must have the same date range and the same opening balances.",
      combineWarn: "This action is not reversible. A backup is taken first, and the current state is saved before combining.",
      combineChoose: "Choose Excel and combine",
      cancel: "Cancel",
      close: "Close",
      kbdTitle: "Malayalam keyboard",
      combineBad: "Data is incompatible. Nothing was combined.",
      combineOk: "Combined successfully.",
      checkCol: "Check",
      hereCol: "These books",
      otherCol: "Other file",
      notSavedExport: "Fix the highlighted problem first, then try again.",
      kbdPick: "Click a name field to type into it",
    },
    ml: {
      alreadyOpen: "മറ്റൊരിടത്ത് തുറന്നിരിക്കുന്നു",
      alreadyOpenBody: "അക്കൗണ്ട് മറ്റൊരു ടാബിൽ തുറന്നിരിക്കുന്നു. അത് അടച്ചശേഷം ഇവിടെ തുടരുക.",
      templeName: "Temple Accounts",
      accountsFy: "കണക്ക് 2026–27",
      activateTitle: "Activate",
      activateBody: "Copy this device ID and paste it on the website under My licences. Paste the licence key you receive below. The key works only on this computer.",
      deviceId: "Device ID",
      activationKey: "Licence key",
      unlock: "Activate",
      activateBad: "This licence key could not be used.",
      copyId: "Copy ID",
      copiedId: "Copied",
      buyLicence: "Buy a licence",
      openLic: "Open .lic file",
      licenceBtn: "Licence",
      licenceActive: "Licensed",
      licenceIdLabel: "Licence ID",
      licenceIssued: "issued",
      licenceNotConfigured: "Licence keys are not configured in this build.",
      noExcelYet: "എക്‌സൽ ഫയൽ ഇല്ല. പുതിയത് തുടങ്ങുക, അല്ലെങ്കിൽ നിലവിലുള്ള പുസ്തകം തുറക്കുക.",
      createExcel: "പുതിയ എക്‌സൽ",
      useExisting: "നിലവിലുള്ള എക്‌സൽ",
      language: "ഭാഷ",
      openingCash: "തുടക്കത്തിലെ പണം",
      openingBank: "തുടക്കത്തിലെ ബാങ്ക്",
      dateFrom: "മുതൽ",
      dateTo: "വരെ",
      save: "സൂക്ഷിക്കുക",
      export: "പുറത്തെടുക്കുക",
      backup: "പകർപ്പ്",
      openAnother: "മറ്റൊരു എക്‌സൽ",
      quit: "അടയ്ക്കുക",
      tabPoojas: "പൂജകൾ",
      tabItems: "ചെലവിനങ്ങൾ",
      tabOrders: "വഴിപാടുകൾ",
      tabExpenses: "ചെലവുകൾ",
      tabDonations: "സംഭാവനകൾ",
      tabDonationTypes: "സംഭാവന ഇനങ്ങൾ",
      addDonationType: "+ സംഭാവന ഇനം ചേർക്കുക",
      newDonationType: "പുതിയ സംഭാവന ഇനം",
      colDonationType: "സംഭാവന ഇനം",
      donationTypeHasDonations: "ഈ സംഭാവന ഇനത്തിന് സംഭാവനകളുണ്ട്. ആദ്യം അവ നീക്കുക.",
      addDonation: "+ സംഭാവന ചേർക്കുക",
      donationWord: "സംഭാവനകൾ",
      donationWord1: "സംഭാവന",
      donationLabel: "സംഭാവന",
      colOptional: "(ഐച്ഛികം)",
      tabPivots: "ചുരുക്കക്കണക്ക്",
      addPooja: "+ പൂജ ചേർക്കുക",
      addItem: "+ ഇനം ചേർക്കുക",
      addOrder: "+ വഴിപാട് ചേർക്കുക",
      addExpense: "+ ചെലവ് ചേർക്കുക",
      colName: "പേര്",
      colFrequency: "ആവൃത്തി",
      colPrice: "തുക",
      colVariable: "തുക മാറാം",
      colDuplicates: "ഒന്നിലധികം അനുവദനീയം",
      colDate: "തീയതി",
      colPooja: "പൂജ",
      colPeriod: "കാലയളവ്",
      colNakshathra: "നക്ഷത്രം",
      colPayment: "അടവ്",
      colRef: "റഫറൻസ് (ഐച്ഛികം)",
      colExpense: "ചെലവ്",
      colPerson: "പേര്",
      colRemarks: "കുറിപ്പ്",
      colMonth: "മാസം",
      colYear: "വർഷം",
      colCount: "എണ്ണം",
      colAmount: "തുക",
      monthly: "മാസക്കണക്ക്",
      yearly: "വർഷക്കണക്ക്",
      income: "വരവ്",
      expenses: "ചെലവ്",
      saved: "സൂക്ഷിച്ചു",
      saving: "സൂക്ഷിക്കുന്നു…",
      notSaved: "സൂക്ഷിച്ചിട്ടില്ല",
      periodClash: "ഈ പൂജ ആ കാലത്തിന് മുമ്പേ ബുക്ക് ചെയ്തിട്ടുണ്ട്. തീയതി അല്ലെങ്കിൽ പൂജ മാറ്റുക.",
      delete: "നീക്കം",
      all: "എല്ലാം",
      noMatches: "ഒന്നും കണ്ടില്ല",
      noRows: "ഒന്നുമില്ല",
      opening: "തുടക്കം",
      closing: "അവസാനം",
      cash: "പണം",
      bank: "ബാങ്ക്",
      fyLine: "{fy}",
      poojaHasOrders: "ഈ പൂജയ്ക്ക് വഴിപാടുകളുണ്ട്. ആദ്യം അവ നീക്കുക.",
      itemHasExpenses: "ഈ ഇനത്തിന് ചെലവുകളുണ്ട്. ആദ്യം അവ നീക്കുക.",
      excelSaved: "എക്‌സൽ സൂക്ഷിച്ചു.",
      exported: "നിലവിലെ കണക്ക് പുറത്തെടുത്തു.",
      backupSaved: "പകർപ്പ് സൂക്ഷിച്ചു: {file}",
      openConfirm: "ഈ എക്‌സൽ കൊണ്ട് ഇപ്പോഴത്തെ കണക്ക് മാറ്റട്ടെ?",
      loadedExcel: "എക്‌സൽ തുറന്നു.",
      loadedFromExcel: "എക്‌സലിലെ മാറ്റങ്ങൾ എടുത്തു.",
      quitMsg: "അക്കൗണ്ട് നിർത്തി. ഈ ടാബ് അടയ്ക്കാം.",
      yearPh: "വർഷം",
      oneTimeHint: "ഒറ്റത്തവണ പൂജയ്ക്ക് ബാധകമല്ല",
      english: "English",
      malayalam: "മലയാളം",
      newPooja: "പുതിയ പൂജ",
      newExpense: "പുതിയ ചെലവ്",
    },
  };

  function lang() {
    const v = ((state && state.settings && state.settings.language) || "en").toLowerCase();
    return v === "ml" ? "ml" : "en";
  }
  function t(key) {
    return I18N.en[key] || key;
  }
  function showVersion(ver) {
    const label = ver ? "v" + ver : "";
    const a = $("app-version");
    const b = $("app-ver");
    if (a) a.textContent = label;
    if (b) b.textContent = label;
    document.title = ver ? "Temple Accounts " + ver : "Temple Accounts";
  }
  // Pivot row for donations: Malayalam when the books are in Malayalam, like the pooja names.
  function donationLabel() {
    return lang() === "ml" ? I18N.ml.donationLabel : I18N.en.donationLabel;
  }
  // One income row per donation type (alphabetical), plus one for donations without a type.
  function donationPivotRows(pred) {
    const types = state.donationTypes || [];
    const list = (state.donations || []).filter(pred);
    const rows = types.map((tp) => {
      const m = list.filter((d) => d.typeId === tp.id);
      return [donationLabel() + " · " + displayName(tp), m.length, m.reduce((a, d) => a + Number(d.amount || 0), 0)];
    });
    const loose = list.filter((d) => !types.some((tp) => tp.id === d.typeId));
    if (loose.length || !types.length) {
      rows.push([donationLabel(), loose.length, loose.reduce((a, d) => a + Number(d.amount || 0), 0)]);
    }
    return rows;
  }
  function vocab(id) {
    if (!id) return "";
    if (lang() !== "ml") return id;
    return PAY_ML[id] || NAKSH_ML[id] || NAME_ML[id] || id;
  }
  function displayName(item) {
    if (!item) return "";
    if (lang() === "ml") return S(item.nameMl || NAME_ML[item.name] || transliterateMl(S(item.name)) || "");
    const en = S(item.name);
    if (isMlText(en)) return transliterateEn(en);
    return en;
  }
  function isMlText(s) {
    return /[\u0D00-\u0D7F]/.test(s || "");
  }
  const PERSON_ML = [
    ["unnikrishnan", "ഉണ്ണികൃഷ്ണൻ"], ["gopalakrishnan", "ഗോപാലകൃഷ്ണൻ"], ["balakrishnan", "ബാലകൃഷ്ണൻ"],
    ["ramachandran", "രാമചന്ദ്രൻ"], ["padmanabhan", "പത്മനാഭൻ"], ["narayanan", "നാരായണൻ"],
    ["krishnan", "കൃഷ്ണൻ"], ["krishna", "കൃഷ്ണ"], ["lakshmi", "ലക്ഷ്മി"],
    ["saraswathi", "സരസ്വതി"], ["saraswati", "സരസ്വതി"], ["ganeshan", "ഗണേശൻ"], ["ganesan", "ഗണേശൻ"],
    ["ganesh", "ഗണേശ്"], ["suresh", "സുരേഷ്"], ["ramesh", "രമേഷ്"], ["rajesh", "രാജേഷ്"], ["mahesh", "മഹേഷ്"],
    ["vineeth", "വിനീത്"], ["anitha", "അനിത"], ["geetha", "ഗീത"], ["radha", "രാധ"],
    ["vishnu", "വിഷ്ണു"], ["shiva", "ശിവ"], ["siva", "ശിവ"], ["devi", "ദേവി"], ["kumar", "കുമാർ"],
    ["nair", "നായർ"], ["menon", "മേനോൻ"], ["pillai", "പിള്ള"], ["kutty", "കുട്ടി"], ["amma", "അമ്മ"],
    ["unni", "ഉണ്ണി"], ["sree", "ശ്രീ"], ["shri", "ശ്രീ"], ["sri", "ശ്രീ"],
  ];
  const CONS = [
    ["nch", "ഞ്ച്"], ["nth", "ന്ത്"], ["ndh", "ന്ധ്"], ["ntr", "ന്ത്ര്"], ["ksh", "ക്ഷ്"],
    ["zh", "ഴ്"], ["ng", "ങ്"], ["nj", "ഞ്"], ["th", "ത്"], ["dh", "ധ്"], ["kh", "ഖ്"],
    ["gh", "ഘ്"], ["ch", "ച്"], ["sh", "ഷ്"], ["bh", "ഭ്"], ["ph", "ഫ്"], ["jh", "ഝ്"],
    ["tt", "ട്ട്"], ["ll", "ള്"], ["rr", "റ്"],
    ["k", "ക്"], ["g", "ഗ്"], ["c", "ക്"], ["j", "ജ്"], ["t", "ട്"], ["d", "ദ്"], ["n", "ന്"],
    ["p", "പ്"], ["b", "ബ്"], ["m", "മ്"], ["y", "യ്"], ["r", "ര്"], ["l", "ല്"], ["v", "വ്"],
    ["w", "വ്"], ["s", "സ്"], ["h", "ഹ്"], ["x", "ക്സ്"], ["z", "സ്"], ["q", "ക്"], ["f", "ഫ്"],
  ];
  const VOW = [
    ["aa", "ാ", "ആ"], ["ee", "ീ", "ഈ"], ["oo", "ൂ", "ഊ"], ["ai", "ൈ", "ഐ"], ["au", "ൗ", "ഔ"],
    ["ii", "ീ", "ഈ"], ["uu", "ൂ", "ഊ"], ["a", "", "അ"], ["e", "േ", "ഏ"], ["i", "ി", "ഇ"],
    ["o", "ോ", "ഓ"], ["u", "ു", "ഉ"],
  ];
  const CHILLU = { "ന്": "ൻ", "ര്": "ർ", "ല്": "ൽ", "ള്": "ൾ", "ണ്": "ൺ" };
  const SKIP_CONS = { c: 1, w: 1, z: 1, q: 1 };
  const CONS_BODY_EN = {};
  const CONS_BODIES = [];
  CONS.forEach((x) => {
    if (SKIP_CONS[x[0]]) return;
    let body = x[1];
    if (body.charAt(body.length - 1) === "്") body = body.slice(0, -1);
    if (!CONS_BODY_EN[body]) {
      CONS_BODY_EN[body] = x[0];
      CONS_BODIES.push(body);
    }
  });
  Object.entries({ "ശ": "sh", "ണ": "n", "ഥ": "th", "ഠ": "t", "ഡ": "d", "ഢ": "dh", "ഛ": "ch", "ഩ": "n" }).forEach(([body, en]) => {
    if (!CONS_BODY_EN[body]) {
      CONS_BODY_EN[body] = en;
      CONS_BODIES.push(body);
    }
  });
  CONS_BODIES.sort((a, b) => b.length - a.length);
  const MATRA_EN = { "െ": "e", "ൊ": "o", "ൌ": "au", "ൃ": "ri" };
  const IND_EN = { "എ": "e", "ഒ": "o" };
  VOW.forEach((x) => {
    if (x[1] && !MATRA_EN[x[1]]) MATRA_EN[x[1]] = x[0];
    if (x[2] && !IND_EN[x[2]]) IND_EN[x[2]] = x[0];
  });
  const MATRAS = Object.keys(MATRA_EN).sort((a, b) => b.length - a.length);
  const INDS = Object.keys(IND_EN).sort((a, b) => b.length - a.length);
  const CHILLU_EN = { "ൻ": "n", "ർ": "r", "ൽ": "l", "ൾ": "l", "ൺ": "n" };
  const PERSON_EN = {};
  PERSON_ML.forEach((x) => {
    if (!PERSON_EN[x[1]]) PERSON_EN[x[1]] = x[0];
  });
  function matchPrefix(s, i, keys) {
    for (let k = 0; k < keys.length; k++) {
      const key = keys[k];
      if (s.indexOf(key, i) === i) return key;
    }
    return "";
  }
  function phoneticMl(word) {
    const s = word.toLowerCase();
    let i = 0;
    let out = "";
    const consKeys = CONS.map((x) => x[0]);
    const vowKeys = VOW.map((x) => x[0]);
    const consMap = {};
    CONS.forEach((x) => { consMap[x[0]] = x[1]; });
    const vowMap = {};
    VOW.forEach((x) => { vowMap[x[0]] = x; });
    while (i < s.length) {
      const cons = matchPrefix(s, i, consKeys);
      if (cons) {
        i += cons.length;
        let cluster = consMap[cons];
        const vow = matchPrefix(s, i, vowKeys);
        if (vow) {
          i += vow.length;
          const matra = vowMap[vow][1];
          if (cluster.charAt(cluster.length - 1) === "്") cluster = cluster.slice(0, -1);
          out += cluster + matra;
        } else {
          out += cluster;
        }
        continue;
      }
      const vow = matchPrefix(s, i, vowKeys);
      if (vow) {
        i += vow.length;
        out += vowMap[vow][2];
        continue;
      }
      out += s.charAt(i);
      i += 1;
    }
    if (word.length === 1 && out.charAt(out.length - 1) === "്") out = out.slice(0, -1);
    const tail = out.slice(-2);
    if (CHILLU[tail]) out = out.slice(0, -2) + CHILLU[tail];
    if (word.length > 2 && out.slice(-2) === "മ്") out = out.slice(0, -2) + "ം";
    return out;
  }
  function transliterateMl(s) {
    return String(s || "").split(/([^A-Za-z]+)/).map((part) => {
      if (!part) return "";
      if (!/^[A-Za-z]+$/.test(part)) return part;
      const low = part.toLowerCase();
      for (let i = 0; i < PERSON_ML.length; i++) {
        if (PERSON_ML[i][0] === low) return PERSON_ML[i][1];
      }
      return phoneticMl(part);
    }).join("");
  }
  function prettyEn(s) {
    return String(s || "").replace(/[A-Za-z]+/g, (w) => w.charAt(0).toUpperCase() + w.slice(1).toLowerCase());
  }
  function phoneticEn(word) {
    const s = String(word || "").replace(/[\u200C\u200D]/g, "");
    let i = 0;
    let out = "";
    while (i < s.length) {
      const ch = s.charAt(i);
      if (CHILLU_EN[ch]) {
        out += CHILLU_EN[ch];
        i += 1;
        continue;
      }
      if (ch === "ം") {
        out += "m";
        i += 1;
        continue;
      }
      const ind = matchPrefix(s, i, INDS);
      if (ind) {
        out += IND_EN[ind];
        i += ind.length;
        continue;
      }
      const cons = matchPrefix(s, i, CONS_BODIES);
      if (cons) {
        i += cons.length;
        out += CONS_BODY_EN[cons];
        if (s.charAt(i) === "്") {
          i += 1;
          continue;
        }
        const mat = matchPrefix(s, i, MATRAS);
        if (mat) {
          out += MATRA_EN[mat];
          i += mat.length;
        } else {
          out += "a";
        }
        continue;
      }
      out += ch;
      i += 1;
    }
    return out;
  }
  function transliterateEn(s) {
    s = String(s || "");
    if (!isMlText(s)) return s;
    return prettyEn(s.split(/([^\u0D00-\u0D7FA-Za-z]+)/).map((part) => {
      if (!part) return "";
      if (!isMlText(part)) return part;
      if (PERSON_EN[part]) return PERSON_EN[part];
      if (EN_FROM_ML[part]) return EN_FROM_ML[part];
      return phoneticEn(part);
    }).join(""));
  }
  function storePerson(typed) {
    const v = S(typed);
    if (!v) return "";
    if (isMlText(v)) return transliterateEn(v);
    return v;
  }
  function personLabel(s) {
    s = S(s);
    if (!s) return "";
    if (lang() === "ml") {
      if (isMlText(s)) return s;
      return transliterateMl(s);
    }
    if (isMlText(s)) return transliterateEn(s);
    return s;
  }
  function commitPerson(row, key, typed) {
    if (!row) return;
    const raw = S(row[key]);
    if (S(typed) === personLabel(raw) && !isMlText(raw)) return;
    row[key] = storePerson(typed);
  }
  function itemOption(item) {
    return {
      id: item.id,
      name: displayName(item),
      search: ((item.name || "") + " " + (item.nameMl || "")).toLowerCase(),
    };
  }
  function autoMl(en) {
    const v = (en || "").trim();
    return NAME_ML[v] || transliterateMl(v);
  }
  function isStockMl(en, ml) {
    if (!ml || ml === en) return true;
    if (NAME_ML[en] === ml) return true;
    if (transliterateMl(en) === ml) return true;
    return (NAME_ML_OLD[en] || []).indexOf(ml) >= 0;
  }
  function ensureMlNames() {
    if (!state) return;
    (state.poojas || []).forEach((p) => {
      const en = (p.name || "").trim();
      const ml = (p.nameMl || "").trim();
      if (isStockMl(en, ml)) p.nameMl = autoMl(en);
      if (!en || isMlText(en)) p.name = EN_FROM_ML[ml] || transliterateEn(ml || en) || en;
    });
    (state.expenseItems || []).forEach((it) => {
      const en = (it.name || "").trim();
      const ml = (it.nameMl || "").trim();
      if (isStockMl(en, ml)) it.nameMl = autoMl(en);
      if (!en || isMlText(en)) it.name = EN_FROM_ML[ml] || transliterateEn(ml || en) || en;
    });
    (state.donationTypes || []).forEach((it) => {
      const en = (it.name || "").trim();
      const ml = (it.nameMl || "").trim();
      if (isStockMl(en, ml)) it.nameMl = autoMl(en);
      if (!en || isMlText(en)) it.name = EN_FROM_ML[ml] || transliterateEn(ml || en) || en;
    });
    (state.orders || []).forEach((o) => {
      if (isMlText(o.name)) o.name = storePerson(o.name);
    });
    (state.donations || []).forEach((d) => {
      if (isMlText(d.name)) d.name = storePerson(d.name);
    });
    (state.expenses || []).forEach((e) => {
      if (isMlText(e.person)) e.person = storePerson(e.person);
    });
    if (state.settings && isMlText(state.settings.templeName)) {
      state.settings.templeName = storePerson(state.settings.templeName);
    }
  }
  function writeMasterName(item, typed) {
    const v = (typed || "").trim();
    const typedMl = isMlText(v);
    if (typedMl || (lang() === "ml" && v)) {
      if (!v) return;
      if (!typedMl) {
        // Latin typed while the sheet language is Malayalam: it is the English name.
        item.name = v;
        item.nameMl = autoMl(v);
        return;
      }
      const prevMl = (item.nameMl || "").trim();
      item.nameMl = v;
      const placeholders = ["New pooja", "New expense", "New donation type"];
      const curEn = (item.name || "").trim();
      const derivedEn = prevMl && curEn === (EN_FROM_ML[prevMl] || transliterateEn(prevMl));
      if (!curEn || placeholders.indexOf(curEn) >= 0 || isMlText(curEn) || derivedEn) {
        item.name = EN_FROM_ML[v] || transliterateEn(v) || item.name || v;
      }
    } else {
      const old = item.name || "";
      item.name = v;
      if (isStockMl(old, item.nameMl || "")) {
        item.nameMl = autoMl(v);
      }
    }
  }
  function paintTemple() {
    if (!state) return;
    const title = $("temple-title");
    if (!title || title.isContentEditable) return;
    const raw = (state.settings.templeName || "").trim();
    title.textContent = raw ? personLabel(raw) : t("templeName");
    title.title = t("editTitle");
    title.setAttribute("data-placeholder", t("templeName"));
  }
  function periodFrom() {
    return ((state && state.settings && state.settings.dateFrom) || "").slice(0, 10);
  }
  function periodTo() {
    return ((state && state.settings && state.settings.dateTo) || "").slice(0, 10);
  }
  function booksStart() {
    return ((state && state.settings && state.settings.fyStart) || periodFrom() || "").slice(0, 10);
  }
  function inPeriod(dateStr) {
    const d = (dateStr || "").slice(0, 10);
    if (d.length < 10) return false;
    const df = periodFrom();
    const dt = periodTo();
    return (!df || d >= df) && (!dt || d <= dt);
  }
  function inView(dateStr) {
    const d = (dateStr || "").slice(0, 10);
    if (d.length < 10) return true;
    return inPeriod(d);
  }
  function isBankMode(mode) {
    return (mode || "") !== "Cash";
  }
  function openingIsSet(n) {
    return Number(n || 0) !== 0;
  }
  function periodOpeningMap() {
    const raw = (state && state.settings && state.settings.periodOpenings) || {};
    return raw && typeof raw === "object" ? raw : {};
  }
  // Everything that brings money in: pooja orders and donations.
  function incomeRows() {
    return [...(state.orders || []), ...(state.donations || [])];
  }
  function applyFlow(cash, bank, dFrom, dTo) {
    if (!dFrom || !dTo || dFrom >= dTo) return { cash, bank };
    incomeRows().forEach((o) => {
      const d = (o.date || "").slice(0, 10);
      if (d.length < 10 || d < dFrom || d >= dTo) return;
      const amt = Number(o.amount || 0);
      if (isBankMode(o.paymentMode)) bank += amt;
      else cash += amt;
    });
    (state.expenses || []).forEach((e) => {
      const d = (e.date || "").slice(0, 10);
      if (d.length < 10 || d < dFrom || d >= dTo) return;
      const amt = Number(e.amount || 0);
      if (isBankMode(e.paymentMode)) bank -= amt;
      else cash -= amt;
    });
    return { cash, bank };
  }
  function openingAt(asOf) {
    let cash = Number((state && state.settings && state.settings.openingCash) || 0);
    let bank = Number((state && state.settings && state.settings.openingBank) || 0);
    const start = booksStart();
    const as = (asOf || "").slice(0, 10);
    if (as.length < 10) return { cash, bank };
    const po = periodOpeningMap();
    const keys = Object.keys(po)
      .map((d) => (d || "").slice(0, 10))
      .filter((d) => d.length === 10 && d >= start && d <= as)
      .sort();
    let cursor = start;
    keys.forEach((k) => {
      const flowed = applyFlow(cash, bank, cursor, k);
      cash = flowed.cash;
      bank = flowed.bank;
      const ov = po[k] || {};
      if (openingIsSet(ov.cash)) cash = Number(ov.cash);
      if (openingIsSet(ov.bank)) bank = Number(ov.bank);
      cursor = k;
    });
    return applyFlow(cash, bank, cursor, as);
  }
  function storedPeriodOpening(df) {
    const ov = periodOpeningMap()[df] || {};
    return { cash: Number(ov.cash || 0), bank: Number(ov.bank || 0) };
  }
  function cashEditable() {
    const df = periodFrom();
    if (openingIsSet(storedPeriodOpening(df).cash)) return false;
    if (df === booksStart() && openingIsSet(state.settings.openingCash)) return false;
    return true;
  }
  function bankEditable() {
    const df = periodFrom();
    if (openingIsSet(storedPeriodOpening(df).bank)) return false;
    if (df === booksStart() && openingIsSet(state.settings.openingBank)) return false;
    return true;
  }
  function setPeriodOpeningField(field, value) {
    const df = periodFrom();
    if (!df) return;
    if (!state.settings.periodOpenings || typeof state.settings.periodOpenings !== "object") {
      state.settings.periodOpenings = {};
    }
    const cur = state.settings.periodOpenings[df] || { cash: 0, bank: 0 };
    cur[field] = Number(value || 0);
    state.settings.periodOpenings[df] = cur;
    if (df === booksStart()) {
      if (field === "cash") state.settings.openingCash = cur.cash;
      if (field === "bank") state.settings.openingBank = cur.bank;
    }
  }
  function defaultViewDate() {
    const today = new Date().toISOString().slice(0, 10);
    const df = periodFrom();
    const dt = periodTo();
    if (df && today < df) return df;
    if (dt && today > dt) return dt;
    return today;
  }
  function formatIso(iso) {
    const names = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
    const parts = (iso || "").split("-");
    if (parts.length < 3) return iso || "";
    return `${Number(parts[2])} ${names[Number(parts[1]) - 1]} ${parts[0]}`;
  }
  const openingUnlocked = { cash: false, bank: false };
  function paintOpening() {
    if (!state) return;
    const cashEl = $("set-cash");
    const bankEl = $("set-bank");
    if (!cashEl || !bankEl) return;
    const { cash, bank } = openingAt(periodFrom());
    cashEl.readOnly = !(cashEditable() || openingUnlocked.cash);
    bankEl.readOnly = !(bankEditable() || openingUnlocked.bank);
    cashEl.title = cashEl.readOnly ? t("editTitle") : "";
    bankEl.title = bankEl.readOnly ? t("editTitle") : "";
    if (document.activeElement !== cashEl) cashEl.value = cash;
    if (document.activeElement !== bankEl) bankEl.value = bank;
  }
  function applyI18n() {
    document.documentElement.lang = lang();
    document.querySelectorAll("[data-i18n]").forEach((el) => {
      const key = el.getAttribute("data-i18n");
      const text = t(key);
      if (text) el.textContent = text;
    });
    const exp = $("btn-export");
    if (exp) {
      exp.title = t("export");
      exp.setAttribute("aria-label", t("export"));
    }
    const quit = $("btn-quit");
    if (quit) {
      quit.title = t("quit");
      quit.setAttribute("aria-label", t("quit"));
    }
    if (state) {
      paintTemple();
      const df = periodFrom();
      const dt = periodTo();
      $("fy-line").textContent = df && dt ? `${formatIso(df)} – ${formatIso(dt)}` : "";
    }
  }
  function mountLang() {
    const host = $("flt-lang");
    if (!host) return;
    const current = lang();
    const existing = host.querySelector(".combo");
    if (existing && existing.dataset.id === current) return;
    host.innerHTML = "";
    host.appendChild(
      combo(
        [
          { id: "en", name: t("english") },
          { id: "ml", name: t("malayalam") },
        ],
        current,
        (id) => {
          if (!state || !id || id === lang()) return;
          state.settings.language = id;
          ensureMlNames();
          scheduleSave();
          renderAll();
        }
      )
    );
  }

  const comboList = document.createElement("div");
  comboList.id = "combo-portal";
  comboList.className = "combo-list";
  comboList.setAttribute("role", "listbox");
  document.body.appendChild(comboList);
  let comboOwner = null;
  let comboItems = [];
  let comboActive = -1;
  let comboApply = null;
  let comboPicking = false;
  let comboChosen = false;
  let comboGuard = 0;

  function hideCombo() {
    comboList.classList.remove("open");
    comboOwner = null;
    comboItems = [];
    comboActive = -1;
    comboApply = null;
    requestAnimationFrame(() => {
      if (!comboList.classList.contains("open")) comboList.innerHTML = "";
    });
  }

  function later(fn) {
    setTimeout(fn, 60);
  }

  function comboEventTarget(e) {
    const t = e.target;
    if (!t) return null;
    return t.nodeType === 1 ? t : t.parentElement;
  }

  function comboHit(e) {
    const el = comboEventTarget(e);
    return !!(el && el.closest && (el.closest("#combo-portal") || el.closest(".combo")));
  }

  function chooseFromList(e) {
    if (comboChosen || !comboApply) return;
    const el = comboEventTarget(e);
    const opt = el && el.closest("[role=option]");
    if (!opt || opt.classList.contains("empty")) return;
    const id = opt.getAttribute("data-combo-id");
    if (id == null) return;
    comboChosen = true;
    comboPicking = true;
    comboGuard += 1;
    e.preventDefault();
    e.stopPropagation();
    const apply = comboApply;
    apply(id);
  }

  function holdComboFocus(e) {
    comboPicking = true;
    const el = comboEventTarget(e);
    if (el && el.closest("[role=option]")) {
      e.preventDefault();
      e.stopPropagation();
    }
  }

  comboList.addEventListener("pointerdown", holdComboFocus, true);
  comboList.addEventListener("mousedown", holdComboFocus, true);
  comboList.addEventListener("pointerup", (e) => {
    const el = comboEventTarget(e);
    if (el && el.closest("[role=option]")) {
      e.preventDefault();
      e.stopPropagation();
      chooseFromList(e);
    }
  }, true);
  comboList.addEventListener("click", (e) => {
    const el = comboEventTarget(e);
    if (el && el.closest("[role=option]")) {
      e.preventDefault();
      e.stopPropagation();
      chooseFromList(e);
    }
  }, true);

  function placeCombo(input) {
    const r = input.getBoundingClientRect();
    const width = Math.max(r.width, 180);
    comboList.style.left = Math.min(r.left, window.innerWidth - width - 8) + "px";
    comboList.style.width = width + "px";
    const below = window.innerHeight - r.bottom;
    if (below < 180 && r.top > below) {
      comboList.style.top = "auto";
      comboList.style.bottom = window.innerHeight - r.top + 4 + "px";
    } else {
      comboList.style.bottom = "auto";
      comboList.style.top = r.bottom + 4 + "px";
    }
  }

  function combo(options, value, onChange, extra) {
    extra = extra || {};
    const allowEmpty = !!extra.allowEmpty;
    const emptyLabel = extra.emptyLabel || t("all");
    const wrap = document.createElement("div");
    wrap.className = "combo";
    const input = document.createElement("input");
    input.type = "text";
    input.autocomplete = "off";
    input.spellcheck = false;
    input.setAttribute("role", "combobox");
    let currentId = value || "";
    wrap.dataset.id = currentId;

    function labelOf(id) {
      if (!id && allowEmpty) return emptyLabel;
      const hit = options.find((o) => o.id === id);
      return hit ? hit.name : "";
    }
    input.value = labelOf(currentId);

    function filtered(q) {
      const query = (q || "").trim().toLowerCase();
      const rows = [];
      if (allowEmpty) rows.push({ id: "", name: emptyLabel });
      options.forEach((o) => {
        const hay = ((o.search || "") + " " + (o.name || "")).toLowerCase();
        if (!query || hay.includes(query)) rows.push(o);
      });
      return rows;
    }

    function pick(id, skipChange) {
      const next = id == null ? "" : String(id);
      const changed = next !== String(currentId || "");
      currentId = next;
      wrap.dataset.id = currentId;
      input.value = labelOf(currentId);
      comboPicking = true;
      comboChosen = true;
      comboGuard += 1;
      if (comboOwner === input) hideCombo();
      if (!skipChange && changed) onChange(next);
    }

    function commitTyped() {
      const q = input.value.trim().toLowerCase();
      if (allowEmpty && (!q || q === emptyLabel.toLowerCase())) {
        pick("");
        return;
      }
      const hay = (o) => ((o.search || "") + " " + (o.name || "")).toLowerCase();
      const exact = options.filter((o) => (o.name || "").toLowerCase() === q);
      const part = options.filter((o) => hay(o).includes(q));
      if (exact.length === 1) pick(exact[0].id);
      else if (q && part.length === 1) pick(part[0].id);
      else {
        input.value = labelOf(currentId);
        if (comboOwner === input) hideCombo();
      }
    }

    function paint(q) {
      comboItems = filtered(q);
      comboActive = -1;
      comboChosen = false;
      comboApply = pick;
      comboList.innerHTML = "";
      if (!comboItems.length) {
        const empty = document.createElement("div");
        empty.className = "empty";
        empty.textContent = t("noMatches");
        comboList.appendChild(empty);
      }
      comboItems.forEach((o, i) => {
        const d = document.createElement("button");
        d.type = "button";
        d.setAttribute("role", "option");
        d.tabIndex = -1;
        d.textContent = o.name;
        d.dataset.comboIndex = String(i);
        d.setAttribute("data-combo-id", o.id);
        if (o.id === currentId) {
          d.classList.add("active");
          comboActive = i;
        }
        comboList.appendChild(d);
      });
      comboOwner = input;
      comboList.classList.add("open");
      placeCombo(input);
    }

    input.addEventListener("focus", () => {
      input.select();
      paint("");
    });
    input.addEventListener("click", () => {
      if (comboOwner !== input || !comboList.classList.contains("open")) paint("");
    });
    input.addEventListener("input", () => paint(input.value));
    input.addEventListener("keydown", (e) => {
      if (!comboList.classList.contains("open") || comboOwner !== input) {
        if (e.key === "ArrowDown") {
          e.preventDefault();
          paint(input.value);
        }
        return;
      }
      const rows = comboList.querySelectorAll("[role=option]");
      if (e.key === "ArrowDown") {
        e.preventDefault();
        comboActive = Math.min(comboActive + 1, rows.length - 1);
      } else if (e.key === "ArrowUp") {
        e.preventDefault();
        comboActive = Math.max(comboActive - 1, 0);
      } else if (e.key === "Enter") {
        e.preventDefault();
        if (comboActive >= 0 && comboItems[comboActive]) pick(comboItems[comboActive].id);
        else if (comboItems.length === 1) pick(comboItems[0].id);
        else if (comboItems.length === 2 && allowEmpty) pick(comboItems[1].id);
        return;
      } else if (e.key === "Escape") {
        e.preventDefault();
        input.value = labelOf(currentId);
        if (comboOwner === input) hideCombo();
        return;
      } else {
        return;
      }
      rows.forEach((row, i) => row.classList.toggle("active", i === comboActive));
      if (rows[comboActive]) rows[comboActive].scrollIntoView({ block: "nearest" });
    });
    input.addEventListener("focusout", (e) => {
      if (e.relatedTarget && comboList.contains(e.relatedTarget)) comboPicking = true;
    });
    input.addEventListener("blur", () => {
      const skipCommit = comboPicking || comboChosen;
      const guard = comboGuard;
      setTimeout(() => {
        if (skipCommit || comboPicking || comboChosen || comboGuard !== guard) {
          comboPicking = false;
          comboChosen = false;
          return;
        }
        commitTyped();
      }, 220);
    });
    wrap.appendChild(input);
    return wrap;
  }

  function namesToOptions(arr) {
    return (arr || []).map((n) => ({
      id: n,
      name: vocab(n),
      search: (n + " " + vocab(n)).toLowerCase(),
    }));
  }

  window.addEventListener("scroll", () => comboOwner && placeCombo(comboOwner), true);
  window.addEventListener("resize", () => comboOwner && placeCombo(comboOwner));
  document.addEventListener("pointerdown", (e) => {
    if (!comboList.classList.contains("open")) return;
    if (comboHit(e)) return;
    hideCombo();
  });

  function uid() {
    return Math.random().toString(16).slice(2) + Date.now().toString(16).slice(-4);
  }

  function showBanner(msg, bad) {
    const el = $("banner");
    if (!msg) {
      el.classList.add("hidden");
      return;
    }
    el.textContent = msg;
    el.classList.remove("hidden");
    el.classList.toggle("bad", !!bad);
  }

  async function api(path, opts) {
    const res = await fetch(path, opts);
    const ct = res.headers.get("content-type") || "";
    if (ct.includes("json")) {
      const data = await res.json();
      if (res.status === 403 && path !== "/api/bootstrap") {
        showActivateScreen();
      }
      if (!res.ok) throw new Error(data.error || res.statusText);
      return data;
    }
    if (!res.ok) throw new Error(res.statusText);
    return res;
  }

  function mergeById(oldList, newList) {
    const prev = new Map();
    (oldList || []).forEach((x) => {
      if (x && x.id != null) prev.set(x.id, x);
    });
    return (newList || []).map((n) => {
      if (!n || n.id == null) return n;
      const o = prev.get(n.id);
      if (!o) return n;
      Object.keys(o).forEach((k) => {
        if (!Object.prototype.hasOwnProperty.call(n, k)) delete o[k];
      });
      Object.assign(o, n);
      return o;
    });
  }

  function applyPayload(data, extra) {
    extra = extra || {};
    const keepLang = extra.fromImport ? "" : (state && state.settings && state.settings.language);
    if (data.state) {
      const incoming = data.state;
      if (state && incoming && !extra.fromImport) {
        incoming.poojas = mergeById(state.poojas, incoming.poojas);
        incoming.expenseItems = mergeById(state.expenseItems, incoming.expenseItems);
        incoming.donationTypes = mergeById(state.donationTypes || [], incoming.donationTypes || []);
        incoming.orders = mergeById(state.orders, incoming.orders);
        incoming.donations = mergeById(state.donations || [], incoming.donations || []);
        incoming.expenses = mergeById(state.expenses, incoming.expenses);
        if (state.settings && incoming.settings) {
          Object.assign(state.settings, incoming.settings);
          incoming.settings = state.settings;
        }
      }
      state = incoming;
    }
    if (data.meta) meta = data.meta;
    if (state && state.settings) {
      let next = (state.settings.language || keepLang || "en").toLowerCase();
      if (next !== "ml") next = "en";
      if (keepLang) next = keepLang === "ml" ? "ml" : "en";
      state.settings.language = next;
    }
    if (meta.excelError) showBanner(meta.excelError, true);
    showVersion((data && data.version) || (meta && meta.version) || "");
    if (state) {
      ensureMlNames();
      applyI18n();
    }
  }

  function setSaveChip(mode) {
    const el = $("save-status");
    if (!el) return;
    el.classList.remove("saving", "pop");
    if (mode === "saving") {
      el.textContent = t("saving");
      el.classList.add("saving");
      return;
    }
    if (mode === "saved") {
      el.textContent = "✓ " + t("saved");
      void el.offsetWidth;
      el.classList.add("pop");
      return;
    }
    el.textContent = "";
  }

  // Saving: edits bump editSeq; one save runs at a time (a second one waits), so replies can
  // never arrive out of order. A reply only touches what the server decided (receipt numbers,
  // sorted pooja / item lists, next receipt) and is ignored for rows edited after it was sent.
  let editSeq = 0;
  let saveRunning = null;
  let saveQueued = null;

  function scheduleSave() {
    dirty = true;
    editSeq += 1;
    const err = orderSaveError();
    paintOrderRows();
    if (err) {
      clearTimeout(saveTimer);
      showBanner(err, true);
      setSaveChip("");
      return;
    }
    if (!meta.excelError) showBanner("");
    setSaveChip("saving");
    clearTimeout(saveTimer);
    saveTimer = setTimeout(saveNow, 400);
  }

  function saveNow() {
    clearTimeout(saveTimer);
    if (!saveRunning) {
      saveRunning = runSave().finally(() => {
        saveRunning = null;
      });
      return saveRunning;
    }
    if (!saveQueued) {
      saveQueued = saveRunning.then(() => {
        saveQueued = null;
        return saveNow();
      });
    }
    return saveQueued;
  }

  function applySaved(data, seq) {
    if (data.meta) meta = data.meta;
    const unchanged = seq === editSeq;
    if (data.receipts) {
      const ids = data.receipts;
      incomeRows().forEach((o) => {
        if (!o.receiptNo && ids[o.id]) o.receiptNo = ids[o.id];
      });
    }
    if (data.settings) {
      state.settings.nextReceipt = data.settings.nextReceipt;
    }
    if (unchanged) {
      if (data.poojas) state.poojas = mergeById(state.poojas, data.poojas);
      if (data.expenseItems) state.expenseItems = mergeById(state.expenseItems, data.expenseItems);
      if (data.donationTypes) state.donationTypes = mergeById(state.donationTypes || [], data.donationTypes);
      ensureMlNames();
    }
    if (meta.excelError) showBanner(meta.excelError, true);
  }

  async function runSave() {
    if (!state || blocked) return false;
    const err = orderSaveError();
    paintOrderRows();
    if (err) {
      showBanner(err, true);
      setSaveChip("");
      return false;
    }
    const seq = editSeq;
    try {
      const data = await api("/api/state", {
        method: "PUT",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ state }),
      });
      applySaved(data, seq);
      if (seq === editSeq) dirty = false;
      if (!meta.excelError) showBanner("");
      if (seq === editSeq) setSaveChip("saved");
      paintOpening();
      if ($("tab-pivots").classList.contains("on")) {
        renderMonthPivot();
        renderYearPivot();
        renderDayPivot();
      }
      return true;
    } catch (err2) {
      showBanner(err2.message, true);
      setSaveChip("");
      paintOrderRows();
      return false;
    }
  }

  function poojaById(id) {
    return (state.poojas || []).find((p) => p.id === id);
  }
  function donationTypeById(id) {
    return (state.donationTypes || []).find((x) => x.id === id);
  }
  function itemById(id) {
    return (state.expenseItems || []).find((e) => e.id === id);
  }
  // Pooja and expense item lists are always alphabetical by the English name.
  function byEnglishName(a, b) {
    const x = S(a.name).toLowerCase();
    const y = S(b.name).toLowerCase();
    return x < y ? -1 : x > y ? 1 : 0;
  }
  function sortMasters() {
    if (!state) return;
    (state.poojas || []).sort(byEnglishName);
    (state.expenseItems || []).sort(byEnglishName);
    (state.donationTypes || []).sort(byEnglishName);
  }
  // After a rename, move the row to its alphabetical place without losing focus.
  function reorderBody(bodyId, list) {
    const body = $(bodyId);
    const rows = new Map();
    body.querySelectorAll("tr[data-id]").forEach((tr) => rows.set(tr.dataset.id, tr));
    const current = [...body.children].map((tr) => tr.dataset.id);
    const wanted = list.map((x) => x.id).filter((id) => rows.has(id));
    if (current.join("|") === wanted.join("|")) return;
    const active = document.activeElement;
    wanted.forEach((id) => body.appendChild(rows.get(id)));
    if (active && active !== document.body && document.activeElement !== active) active.focus();
  }

  function livePooja(id) {
    return poojaById(id);
  }
  function liveItem(id) {
    return itemById(id);
  }
  function liveOrder(id) {
    return (state.orders || []).find((x) => x.id === id);
  }
  function liveDonation(id) {
    return (state.donations || []).find((x) => x.id === id);
  }
  function liveExpense(id) {
    return (state.expenses || []).find((x) => x.id === id);
  }

  function renderPoojas() {
    hideCombo();
    const body = $("pooja-body");
    body.innerHTML = "";
    sortMasters();
    (state.poojas || []).forEach((p) => {
      const tr = document.createElement("tr");
      tr.dataset.id = p.id;
      const freq = combo(
        namesToOptions(meta.frequencies || ["one", "day", "month", "year", "duration"]),
        p.frequency,
        (id) => {
          const row = livePooja(p.id);
          if (!row) return;
          row.frequency = id;
          if (row.frequency === "one") row.duplicatesAllowed = true;
          scheduleSave();
          later(() => {
            renderPoojas();
            renderOrders();
          });
        }
      );
      const price = document.createElement("input");
      price.type = "number";
      price.min = "0";
      price.step = "0.01";
      price.value = p.price;
      price.addEventListener("change", () => {
        const row = livePooja(p.id);
        if (!row) return;
        row.price = Number(price.value || 0);
        (state.orders || []).forEach((o) => {
          if (o.poojaId === row.id) o.amount = row.price;
        });
        scheduleSave();
        later(() => renderOrders());
      });
      const variable = document.createElement("input");
      variable.type = "checkbox";
      variable.checked = !!p.variable;
      variable.addEventListener("change", () => {
        const row = livePooja(p.id);
        if (!row) return;
        row.variable = variable.checked;
        scheduleSave();
      });
      const dup = document.createElement("input");
      dup.type = "checkbox";
      dup.checked = !!p.duplicatesAllowed;
      dup.disabled = p.frequency === "one";
      dup.title = p.frequency === "one" ? t("oneTimeHint") : "";
      dup.addEventListener("change", () => {
        const row = livePooja(p.id);
        if (!row) return;
        row.duplicatesAllowed = dup.checked;
        scheduleSave();
      });
      const name = document.createElement("input");
      name.value = displayName(p);
      const commitPoojaName = (rerender) => {
        const row = livePooja(p.id);
        if (!row) return;
        writeMasterName(row, name.value);
        scheduleSave();
        if (rerender) {
          sortMasters();
          reorderBody("pooja-body", state.poojas);
          renderOrders();
          renderPivots();
        }
      };
      name.addEventListener("input", () => commitPoojaName(false));
      name.addEventListener("change", () => commitPoojaName(true));
      const del = document.createElement("button");
      del.className = "btn danger";
      del.textContent = t("delete");
      del.addEventListener("click", () => {
        if (state.orders.some((o) => o.poojaId === p.id)) {
          showBanner(t("poojaHasOrders"), true);
          return;
        }
        state.poojas = (state.poojas || []).filter((x) => x.id !== p.id);
        scheduleSave();
        renderPoojas();
      });
      const td = (...nodes) => {
        const c = document.createElement("td");
        nodes.forEach((n) => c.appendChild(n));
        return c;
      };
      tr.append(td(name), td(freq), td(price), td(variable), td(dup), td(del));
      body.appendChild(tr);
    });
  }

  function renderItems() {
    hideCombo();
    const body = $("item-body");
    body.innerHTML = "";
    sortMasters();
    (state.expenseItems || []).forEach((it) => {
      const tr = document.createElement("tr");
      tr.dataset.id = it.id;
      const name = document.createElement("input");
      name.value = displayName(it);
      const commitItemName = (rerender) => {
        const row = liveItem(it.id);
        if (!row) return;
        writeMasterName(row, name.value);
        scheduleSave();
        if (rerender) {
          sortMasters();
          reorderBody("item-body", state.expenseItems);
          renderExpenses();
          renderPivots();
        }
      };
      name.addEventListener("input", () => commitItemName(false));
      name.addEventListener("change", () => commitItemName(true));
      const price = document.createElement("input");
      price.type = "number";
      price.min = "0";
      price.step = "0.01";
      price.value = it.price;
      price.addEventListener("change", () => {
        const row = liveItem(it.id);
        if (!row) return;
        row.price = Number(price.value || 0);
        scheduleSave();
      });
      const variable = document.createElement("input");
      variable.type = "checkbox";
      variable.checked = !!it.variable;
      variable.addEventListener("change", () => {
        const row = liveItem(it.id);
        if (!row) return;
        row.variable = variable.checked;
        scheduleSave();
      });
      const del = document.createElement("button");
      del.className = "btn danger";
      del.textContent = t("delete");
      del.addEventListener("click", () => {
        if (state.expenses.some((e) => e.itemId === it.id)) {
          showBanner(t("itemHasExpenses"), true);
          return;
        }
        state.expenseItems = (state.expenseItems || []).filter((x) => x.id !== it.id);
        scheduleSave();
        renderItems();
      });
      const td = (n) => {
        const c = document.createElement("td");
        c.appendChild(n);
        return c;
      };
      tr.append(td(name), td(price), td(variable), td(del));
      body.appendChild(tr);
    });
  }

  function renderDonationTypes() {
    hideCombo();
    const body = $("dtype-body");
    body.innerHTML = "";
    sortMasters();
    (state.donationTypes || []).forEach((it) => {
      const tr = document.createElement("tr");
      tr.dataset.id = it.id;
      const name = document.createElement("input");
      name.value = displayName(it);
      const commitName = (rerender) => {
        const row = donationTypeById(it.id);
        if (!row) return;
        writeMasterName(row, name.value);
        scheduleSave();
        if (rerender) {
          sortMasters();
          reorderBody("dtype-body", state.donationTypes);
          renderDonations();
          renderPivots();
        }
      };
      name.addEventListener("input", () => commitName(false));
      name.addEventListener("change", () => commitName(true));
      const del = document.createElement("button");
      del.className = "btn danger";
      del.textContent = t("delete");
      del.addEventListener("click", () => {
        if ((state.donations || []).some((d) => d.typeId === it.id)) {
          showBanner(t("donationTypeHasDonations"), true);
          return;
        }
        state.donationTypes = (state.donationTypes || []).filter((x) => x.id !== it.id);
        scheduleSave();
        renderDonationTypes();
        renderDonations();
      });
      const td = (n) => {
        const c = document.createElement("td");
        c.appendChild(n);
        return c;
      };
      tr.append(td(name), td(del));
      body.appendChild(tr);
    });
  }

  function lastDay(ym) {
    const y = Number(ym.slice(0, 4));
    const m = Number(ym.slice(5, 7));
    const d = new Date(y, m, 0).getDate();
    return `${ym.slice(0, 7)}-${String(d).padStart(2, "0")}`;
  }

  function periodBounds(order, pooja) {
    const freq = (pooja && pooja.frequency) || "day";
    const start = (order.periodStart || order.date || "").slice(0, 10);
    const end = (order.periodEnd || start).slice(0, 10);
    if (freq === "one" || freq === "day") {
      const d = start || (order.date || "").slice(0, 10);
      return [d, d];
    }
    if (freq === "month") {
      const ym = (start || "").slice(0, 7);
      if (ym.length < 7) return [start, end];
      return [ym + "-01", lastDay(ym)];
    }
    if (freq === "year") {
      const y = (start || "").slice(0, 4);
      return [y + "-01-01", y + "-12-31"];
    }
    return [start, end];
  }

  // order id -> an order it overlaps (same pooja, overlapping period). Only poojas that forbid
  // duplicates are checked; orders are grouped per pooja and swept in start order.
  function clashMap() {
    const out = {};
    const poojas = new Map((state.poojas || []).map((p) => [p.id, p]));
    const groups = new Map();
    (state.orders || []).forEach((o) => {
      const pooja = poojas.get(o.poojaId);
      if (!pooja || pooja.frequency === "one" || pooja.duplicatesAllowed !== false) return;
      const [a, b] = periodBounds(o, pooja);
      if (!a || !b) return;
      if (!groups.has(o.poojaId)) groups.set(o.poojaId, []);
      groups.get(o.poojaId).push([a, b, o]);
    });
    groups.forEach((rows) => {
      rows.sort((x, y) => (x[0] < y[0] ? -1 : x[0] > y[0] ? 1 : 0));
      let topEnd = "";
      let top = null;
      rows.forEach(([a, b, o]) => {
        if (top && a <= topEnd) {
          out[o.id] = top;
          if (!out[top.id]) out[top.id] = o;
        }
        if (!top || b > topEnd) {
          topEnd = b;
          top = o;
        }
      });
    });
    return out;
  }

  function orderSaveError() {
    if (!state) return "";
    const map = clashMap();
    for (const o of state.orders || []) {
      const other = map[o.id];
      if (other) return `${t("periodClash")} (${formatIso(S(o.date).slice(0, 10))})`;
    }
    return "";
  }

  function paintOrderRows() {
    const bad = clashMap();
    document.querySelectorAll("#order-body tr").forEach((tr) => {
      tr.classList.toggle("row-bad", !!bad[tr.dataset.id]);
    });
  }

  function dupButton(onClick) {
    const b = document.createElement("button");
    b.type = "button";
    b.className = "btn icon-btn dup";
    b.title = t("duplicate");
    b.setAttribute("aria-label", t("duplicate"));
    b.innerHTML =
      '<svg viewBox="0 0 24 24" aria-hidden="true"><path fill="currentColor" d="M16 1H4a2 2 0 0 0-2 2v14h2V3h12V1zm3 4H8a2 2 0 0 0-2 2v14a2 2 0 0 0 2 2h11a2 2 0 0 0 2-2V7a2 2 0 0 0-2-2zm0 16H8V7h11v14z"/></svg>';
    b.addEventListener("click", onClick);
    return b;
  }
  function actionsCell(...nodes) {
    const c = document.createElement("td");
    const wrap = document.createElement("div");
    wrap.className = "row-actions";
    nodes.forEach((n) => wrap.appendChild(n));
    c.appendChild(wrap);
    return c;
  }

  function periodCell(order, pooja) {
    const wrap = document.createElement("div");
    wrap.className = "period";
    const freq = (pooja && pooja.frequency) || "day";
    if (freq === "month") {
      const i = document.createElement("input");
      i.type = "month";
      i.value = (order.periodStart || order.date || "").slice(0, 7);
      i.addEventListener("change", () => {
        const row = liveOrder(order.id) || order;
        row.periodStart = i.value ? i.value + "-01" : "";
        row.periodEnd = row.periodStart;
        scheduleSave();
      });
      wrap.appendChild(i);
    } else if (freq === "year") {
      const i = document.createElement("input");
      i.type = "number";
      i.min = "2000";
      i.max = "2100";
      i.placeholder = t("yearPh");
      i.value = (order.periodStart || "").slice(0, 4);
      i.addEventListener("change", () => {
        const row = liveOrder(order.id) || order;
        const y = i.value;
        row.periodStart = y ? y + "-01-01" : "";
        row.periodEnd = y ? y + "-12-31" : "";
        scheduleSave();
      });
      wrap.appendChild(i);
    } else if (freq === "duration") {
      const a = document.createElement("input");
      const b = document.createElement("input");
      a.type = b.type = "date";
      a.value = order.periodStart || "";
      b.value = order.periodEnd || "";
      a.addEventListener("change", () => {
        const row = liveOrder(order.id) || order;
        row.periodStart = a.value;
        scheduleSave();
      });
      b.addEventListener("change", () => {
        const row = liveOrder(order.id) || order;
        row.periodEnd = b.value;
        scheduleSave();
      });
      wrap.append(a, b);
    } else {
      const i = document.createElement("input");
      i.type = "date";
      i.value = order.periodStart || order.date || "";
      i.addEventListener("change", () => {
        const row = liveOrder(order.id) || order;
        row.periodStart = i.value;
        row.periodEnd = i.value;
        scheduleSave();
      });
      wrap.appendChild(i);
    }
    return wrap;
  }

  // --- Orders / Expenses: Daily · Monthly · Yearly views -----------------------------------
  // A view holds only the rows of one day, one month or the whole period. Entries can be added
  // in the Daily view only; the day shown there is stamped on every new row.

  const PAGE_ROWS = 100;
  const scope = { orders: "daily", donations: "daily", expenses: "daily", day: "", month: "" };
  const shown = { orders: PAGE_ROWS, donations: PAGE_ROWS, expenses: PAGE_ROWS };
  const KIND = {
    orders: { id: "order", list: () => state.orders || [], render: () => renderOrders() },
    donations: { id: "donation", list: () => state.donations || [], render: () => renderDonations() },
    expenses: { id: "expense", list: () => state.expenses || [], render: () => renderExpenses() },
  };

  function isoPlus(iso, delta) {
    const d = new Date(iso + "T00:00:00Z");
    d.setUTCDate(d.getUTCDate() + delta);
    return d.toISOString().slice(0, 10);
  }
  function clampDay(day) {
    const df = periodFrom();
    const dt = periodTo();
    if (!day || day.length < 10) return defaultViewDate();
    if (df && day < df) return df;
    if (dt && day > dt) return dt;
    return day;
  }
  function workDay() {
    scope.day = clampDay(scope.day);
    return scope.day;
  }
  function workMonth() {
    const months = viewMonths();
    if (!months.length) return "";
    if (!months.includes(scope.month)) {
      const cur = workDay().slice(0, 7);
      scope.month = months.includes(cur) ? cur : months[months.length - 1];
    }
    return scope.month;
  }

  function inScope(kind, row) {
    const d = S(row.date).slice(0, 10);
    if (d.length < 10) return true; // rows without a date stay visible so they can be fixed
    const view = scope[kind];
    if (view === "daily") return d === workDay();
    if (view === "monthly") return d.slice(0, 7) === workMonth() && inPeriod(d);
    return inPeriod(d);
  }
  function scopedRows(kind) {
    return KIND[kind].list().filter((r) => inScope(kind, r));
  }

  function updateScopeUI(kind, rows) {
    const id = KIND[kind].id;
    const view = scope[kind];
    document.querySelectorAll(`#${id}-switch .btn`).forEach((b) => {
      b.classList.toggle("primary", b.dataset.view === view);
    });
    const total = rows.reduce((a, r) => a + Number(r.amount || 0), 0);
    const n = rows.length;
    const kindWord = { orders: ["orderWord1", "orderWord"], donations: ["donationWord1", "donationWord"], expenses: ["expenseWord1", "expenseWord"] }[kind];
    const word = n === 1 ? kindWord[0] : kindWord[1];
    $(id + "-summary").textContent = `${n} ${t(word)} · ${money(total)}`;
    const add = $("add-" + id);
    add.disabled = view !== "daily";
    add.title = view !== "daily" ? t("addDailyOnly") : "";
    $(id + "-hint").classList.toggle("hidden", view === "daily");
    const more = $(id + "-more");
    const left = n - shown[kind];
    more.classList.toggle("hidden", left <= 0);
    if (left > 0) {
      $(id + "-more-btn").textContent = t("showMore").replace("{n}", Math.min(PAGE_ROWS, left)).replace("{left}", left);
    }
  }

  function mountScope(kind) {
    if (!state) return;
    const id = KIND[kind].id;
    const host = $(id + "-scope");
    host.innerHTML = "";
    const view = scope[kind];
    if (view === "daily") {
      const day = workDay();
      const prev = document.createElement("button");
      prev.type = "button";
      prev.className = "btn icon-btn";
      prev.textContent = "‹";
      prev.title = t("prevDay");
      prev.setAttribute("aria-label", t("prevDay"));
      const next = prev.cloneNode(false);
      next.textContent = "›";
      next.title = t("nextDay");
      next.setAttribute("aria-label", t("nextDay"));
      const input = document.createElement("input");
      input.type = "date";
      input.value = day;
      if (periodFrom()) input.min = periodFrom();
      if (periodTo()) input.max = periodTo();
      const today = document.createElement("button");
      today.type = "button";
      today.className = "btn";
      today.textContent = t("today");
      const go = (d) => setWorkDay(d);
      prev.addEventListener("click", () => go(isoPlus(workDay(), -1)));
      next.addEventListener("click", () => go(isoPlus(workDay(), 1)));
      today.addEventListener("click", () => go(defaultViewDate()));
      input.addEventListener("change", () => {
        if (input.value) go(input.value);
        else input.value = workDay();
      });
      const dayName = document.createElement("span");
      dayName.className = "muted";
      dayName.textContent = dayLabel(day).split(" · ")[1] || "";
      host.append(prev, input, next, today, dayName);
    } else if (view === "monthly") {
      const months = viewMonths().map((m) => ({ id: m, name: monthLabel(m) }));
      host.appendChild(
        combo(months, workMonth(), (m) => {
          scope.month = m;
          shown.orders = shown.donations = shown.expenses = PAGE_ROWS;
          renderScoped();
        })
      );
    } else {
      const span = document.createElement("span");
      span.className = "muted";
      span.textContent = `${formatIso(periodFrom())} – ${formatIso(periodTo())}`;
      host.appendChild(span);
    }
  }

  function setWorkDay(d) {
    scope.day = clampDay(d);
    shown.orders = shown.donations = shown.expenses = PAGE_ROWS;
    hideCombo();
    renderScoped();
  }

  function renderScoped() {
    ["orders", "donations", "expenses"].forEach((k) => {
      mountScope(k);
      KIND[k].render();
    });
  }

  function setView(kind, view) {
    if (scope[kind] === view) return;
    scope[kind] = view;
    shown[kind] = PAGE_ROWS;
    hideCombo();
    mountScope(kind);
    KIND[kind].render();
  }

  ["orders", "donations", "expenses"].forEach((kind) => {
    const id = KIND[kind].id;
    document.querySelectorAll(`#${id}-switch .btn`).forEach((b) => {
      b.addEventListener("click", () => setView(kind, b.dataset.view));
    });
    $(id + "-more-btn").addEventListener("click", () => {
      shown[kind] += PAGE_ROWS;
      KIND[kind].render();
    });
  });

  // Malayalam spelling the user corrected by hand (name / person), kept next to the Latin name.
  function personView(latin, ml) {
    if (lang() === "ml" && S(ml)) return S(ml);
    return personLabel(latin);
  }

  function editDistance(a, b) {
    const m = a.length;
    const n = b.length;
    let prev = Array.from({ length: n + 1 }, (_, j) => j);
    for (let i = 1; i <= m; i += 1) {
      const cur = [i];
      for (let j = 1; j <= n; j += 1) {
        cur[j] = Math.min(prev[j] + 1, cur[j - 1] + 1, prev[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
      }
      prev = cur;
    }
    return prev[n];
  }
  function similarLatin(a, b) {
    const x = S(a).toLowerCase();
    const y = S(b).toLowerCase();
    if (x === y) return true;
    return editDistance(x, y) <= Math.max(2, Math.floor(0.34 * Math.max(x.length, y.length)));
  }

  // typed: what is in the box. key / mlKey: the Latin field and its Malayalam spelling.
  function commitPersonRow(row, key, mlKey, typed) {
    if (!row) return;
    const v = S(typed);
    const curLatin = S(row[key]);
    const curMl = S(row[mlKey]);
    if (v === personView(curLatin, curMl) && !isMlText(curLatin)) return;
    if (!v) {
      row[key] = "";
      row[mlKey] = "";
      return;
    }
    if (isMlText(v)) {
      // Malayalam typed (or fixed with the on-screen keyboard): remember the spelling. The Latin
      // name only changes when this is clearly a different name, not a spelling correction.
      const derived = transliterateEn(v);
      row[mlKey] = v;
      if (!curLatin || isMlText(curLatin) || !similarLatin(derived, curLatin)) row[key] = derived;
    } else {
      const latin = storePerson(v);
      if (latin !== curLatin) row[mlKey] = "";
      row[key] = latin;
    }
  }

  // After a spelling fix is final, give the same fix to every other row with the same name.
  function spreadMlFix(row, key, mlKey, shownBefore) {
    const latin = S(row[key]).toLowerCase();
    const ml = S(row[mlKey]);
    if (!latin || !ml) return;
    const apply = (list, k, mk) => {
      list.forEach((r) => {
        if (r === row || S(r[k]).toLowerCase() !== latin) return;
        const cur = S(r[mk]);
        if (cur ? cur === shownBefore : personLabel(r[k]) === shownBefore || transliterateMl(S(r[k])) === shownBefore) {
          r[mk] = ml;
        }
      });
    };
    apply(state.orders || [], "name", "nameMl");
    apply(state.donations || [], "name", "nameMl");
    apply(state.expenses || [], "person", "personMl");
    refreshPersonInputs();
  }

  function refreshPersonInputs() {
    document.querySelectorAll("#order-body tr[data-id]").forEach((tr) => {
      const r = liveOrder(tr.dataset.id);
      const inp = tr.querySelector("input[data-person]");
      if (r && inp && document.activeElement !== inp) inp.value = personView(r.name, r.nameMl);
    });
    document.querySelectorAll("#donation-body tr[data-id]").forEach((tr) => {
      const r = liveDonation(tr.dataset.id);
      const inp = tr.querySelector("input[data-person]");
      if (r && inp && document.activeElement !== inp) inp.value = personView(r.name, r.nameMl);
    });
    document.querySelectorAll("#expense-body tr[data-id]").forEach((tr) => {
      const r = liveExpense(tr.dataset.id);
      const inp = tr.querySelector("input[data-person]");
      if (r && inp && document.activeElement !== inp) inp.value = personView(r.person, r.personMl);
    });
  }

  function personInput(getRow, key, mlKey, initial) {
    const input = document.createElement("input");
    input.dataset.person = "1";
    input.value = initial;
    let before = initial;
    input.addEventListener("focus", () => {
      before = input.value;
    });
    input.addEventListener("input", () => {
      commitPersonRow(getRow(), key, mlKey, input.value);
      scheduleSave();
    });
    input.addEventListener("change", () => {
      const row = getRow();
      commitPersonRow(row, key, mlKey, input.value);
      if (row && isMlText(S(row[mlKey])) && input.value !== before) spreadMlFix(row, key, mlKey, before);
      before = input.value;
      scheduleSave();
    });
    return input;
  }

  function renderOrders() {
    hideCombo();
    const body = $("order-body");
    body.innerHTML = "";
    const rows = scopedRows("orders");
    const opts = (state.poojas || []).map(itemOption);
    const frag = document.createDocumentFragment();
    rows.slice(0, shown.orders).forEach((o) => frag.appendChild(orderRow(o, opts)));
    body.appendChild(frag);
    updateScopeUI("orders", rows);
    paintOrderRows();
  }

  function orderRow(o, opts) {
    const tr = document.createElement("tr");
    tr.dataset.id = o.id;
    const date = document.createElement("input");
    date.type = "date";
    date.value = o.date || "";
    date.addEventListener("change", () => {
      const row = liveOrder(o.id);
      if (!row) return;
      row.date = date.value;
      if (!row.periodStart) {
        row.periodStart = date.value;
        row.periodEnd = date.value;
      }
      scheduleSave();
      if (!inScope("orders", row)) renderOrders();
    });
    const pooja = poojaById(o.poojaId);
    const poojaCombo = combo(opts, o.poojaId, (id) => {
      const row = liveOrder(o.id);
      if (!row) return;
      const prev = poojaById(row.poojaId);
      row.poojaId = id;
      const p = poojaById(id);
      row.amount = p ? Number(p.price || 0) : 0;
      if (!row.periodStart) {
        row.periodStart = row.date;
        row.periodEnd = row.date;
      }
      scheduleSave();
      const prevFreq = (prev && prev.frequency) || "day";
      const nextFreq = (p && p.frequency) || "day";
      later(() => {
        const cur = liveOrder(o.id) || row;
        if (prevFreq !== nextFreq) renderOrders();
        else {
          amount.value = cur.amount || "";
          amount.readOnly = true;
          updateScopeUI("orders", scopedRows("orders"));
        }
      });
    });
    const amount = document.createElement("input");
    amount.type = "number";
    amount.min = "0";
    amount.step = "0.01";
    if (pooja) o.amount = Number(pooja.price || 0);
    amount.value = o.amount || "";
    amount.readOnly = true;
    amount.title = displayName(pooja) || "";
    const name = personInput(() => liveOrder(o.id), "name", "nameMl", personView(o.name, o.nameMl));
    const nak = combo(namesToOptions(meta.nakshathras || []), o.nakshathra, (id) => {
      const row = liveOrder(o.id);
      if (!row) return;
      row.nakshathra = id;
      scheduleSave();
    });
    const pay = combo(namesToOptions(meta.paymentModes || ["Cash", "Bank", "UPI", "Cheque"]), o.paymentMode || "Cash", (id) => {
      const row = liveOrder(o.id);
      if (!row) return;
      row.paymentMode = id;
      scheduleSave();
    });
    const ref = document.createElement("input");
    ref.value = o.refNumber || "";
    ref.addEventListener("change", () => {
      const row = liveOrder(o.id);
      if (!row) return;
      row.refNumber = ref.value.trim();
      scheduleSave();
    });
    const del = document.createElement("button");
    del.className = "btn danger";
    del.textContent = t("delete");
    del.addEventListener("click", () => {
      state.orders = (state.orders || []).filter((x) => x.id !== o.id);
      scheduleSave();
      renderOrders();
    });
    const dup = dupButton(() => {
      const list = state.orders || [];
      const at = list.findIndex((x) => x.id === o.id);
      if (at < 0) return;
      list.splice(at + 1, 0, Object.assign({}, list[at], { id: uid(), receiptNo: 0 }));
      scheduleSave();
      renderOrders();
    });
    const td = (n) => {
      const c = document.createElement("td");
      c.appendChild(n);
      return c;
    };
    tr.append(td(date), td(poojaCombo), td(periodCell(o, pooja)), td(amount), td(name), td(nak), td(pay), td(ref), actionsCell(dup, del));
    return tr;
  }

  function renderDonations() {
    hideCombo();
    const body = $("donation-body");
    body.innerHTML = "";
    const rows = scopedRows("donations");
    const frag = document.createDocumentFragment();
    rows.slice(0, shown.donations).forEach((d) => frag.appendChild(donationRow(d)));
    body.appendChild(frag);
    updateScopeUI("donations", rows);
  }

  // Same layout as an order, but there is no pooja: the amount is free and the name and
  // nakshathra may stay empty.
  function donationRow(d) {
    const tr = document.createElement("tr");
    tr.dataset.id = d.id;
    const date = document.createElement("input");
    date.type = "date";
    date.value = d.date || "";
    date.addEventListener("change", () => {
      const row = liveDonation(d.id);
      if (!row) return;
      row.date = date.value;
      scheduleSave();
      if (!inScope("donations", row)) renderDonations();
    });
    const typeCombo = combo((state.donationTypes || []).map(itemOption), d.typeId, (id) => {
      const row = liveDonation(d.id);
      if (!row) return;
      row.typeId = id;
      scheduleSave();
    }, { allowEmpty: true, emptyLabel: "—" });
    const amount = document.createElement("input");
    amount.type = "number";
    amount.min = "0";
    amount.step = "0.01";
    amount.value = d.amount || "";
    amount.addEventListener("change", () => {
      const row = liveDonation(d.id);
      if (!row) return;
      row.amount = Number(amount.value || 0);
      scheduleSave();
      updateScopeUI("donations", scopedRows("donations"));
    });
    const name = personInput(() => liveDonation(d.id), "name", "nameMl", personView(d.name, d.nameMl));
    const nak = combo(namesToOptions(meta.nakshathras || []), d.nakshathra, (id) => {
      const row = liveDonation(d.id);
      if (!row) return;
      row.nakshathra = id;
      scheduleSave();
    }, { allowEmpty: true, emptyLabel: "—" });
    const pay = combo(namesToOptions(meta.paymentModes || ["Cash", "Bank", "UPI", "Cheque"]), d.paymentMode || "Cash", (id) => {
      const row = liveDonation(d.id);
      if (!row) return;
      row.paymentMode = id;
      scheduleSave();
    });
    const ref = document.createElement("input");
    ref.value = d.refNumber || "";
    ref.addEventListener("change", () => {
      const row = liveDonation(d.id);
      if (!row) return;
      row.refNumber = ref.value.trim();
      scheduleSave();
    });
    const remarks = document.createElement("input");
    remarks.value = d.remarks || "";
    const saveRemarks = () => {
      const row = liveDonation(d.id);
      if (!row) return;
      row.remarks = remarks.value.trim();
      scheduleSave();
    };
    remarks.addEventListener("input", saveRemarks);
    remarks.addEventListener("change", saveRemarks);
    const del = document.createElement("button");
    del.className = "btn danger";
    del.textContent = t("delete");
    del.addEventListener("click", () => {
      state.donations = (state.donations || []).filter((x) => x.id !== d.id);
      scheduleSave();
      renderDonations();
    });
    const dup = dupButton(() => {
      const list = state.donations || [];
      const at = list.findIndex((x) => x.id === d.id);
      if (at < 0) return;
      list.splice(at + 1, 0, Object.assign({}, list[at], { id: uid(), receiptNo: 0 }));
      scheduleSave();
      renderDonations();
    });
    const td = (n) => {
      const c = document.createElement("td");
      c.appendChild(n);
      return c;
    };
    tr.append(td(date), td(typeCombo), td(amount), td(name), td(nak), td(pay), td(ref), td(remarks), actionsCell(dup, del));
    return tr;
  }

  function renderExpenses() {
    hideCombo();
    const body = $("expense-body");
    body.innerHTML = "";
    const rows = scopedRows("expenses");
    const opts = (state.expenseItems || []).map(itemOption);
    const frag = document.createDocumentFragment();
    rows.slice(0, shown.expenses).forEach((e) => frag.appendChild(expenseRow(e, opts)));
    body.appendChild(frag);
    updateScopeUI("expenses", rows);
  }

  function expenseRow(e, opts) {
    const tr = document.createElement("tr");
    tr.dataset.id = e.id;
    const date = document.createElement("input");
    date.type = "date";
    date.value = e.date || "";
    date.addEventListener("change", () => {
      const row = liveExpense(e.id);
      if (!row) return;
      row.date = date.value;
      scheduleSave();
      if (!inScope("expenses", row)) renderExpenses();
    });
    const it = itemById(e.itemId);
    const comboEl = combo(opts, e.itemId, (id) => {
      const row = liveExpense(e.id);
      if (!row) return;
      row.itemId = id;
      const item = itemById(id);
      if (item && !item.variable) row.amount = item.price;
      scheduleSave();
      later(() => {
        const cur = liveExpense(e.id) || row;
        amount.value = cur.amount || "";
        amount.readOnly = !!(item && !item.variable);
        updateScopeUI("expenses", scopedRows("expenses"));
      });
    });
    const amount = document.createElement("input");
    amount.type = "number";
    amount.min = "0";
    amount.step = "0.01";
    amount.value = e.amount || "";
    amount.readOnly = !!(it && !it.variable);
    amount.addEventListener("change", () => {
      const row = liveExpense(e.id);
      if (!row) return;
      row.amount = Number(amount.value || 0);
      scheduleSave();
      updateScopeUI("expenses", scopedRows("expenses"));
    });
    const person = personInput(() => liveExpense(e.id), "person", "personMl", personView(e.person, e.personMl));
    const remarks = document.createElement("input");
    remarks.value = e.remarks || "";
    const saveRemarks = () => {
      const row = liveExpense(e.id);
      if (!row) return;
      row.remarks = remarks.value.trim();
      scheduleSave();
    };
    remarks.addEventListener("input", saveRemarks);
    remarks.addEventListener("change", saveRemarks);
    const pay = combo(namesToOptions(meta.paymentModes || ["Cash", "Bank", "UPI", "Cheque"]), e.paymentMode || "Cash", (id) => {
      const row = liveExpense(e.id);
      if (!row) return;
      row.paymentMode = id;
      scheduleSave();
    });
    const del = document.createElement("button");
    del.className = "btn danger";
    del.textContent = t("delete");
    del.addEventListener("click", () => {
      state.expenses = (state.expenses || []).filter((x) => x.id !== e.id);
      scheduleSave();
      renderExpenses();
    });
    const td = (n) => {
      const c = document.createElement("td");
      c.appendChild(n);
      return c;
    };
    const dup = dupButton(() => {
      const list = state.expenses || [];
      const at = list.findIndex((x) => x.id === e.id);
      if (at < 0) return;
      list.splice(at + 1, 0, Object.assign({}, list[at], { id: uid() }));
      scheduleSave();
      renderExpenses();
    });
    tr.append(td(date), td(comboEl), td(amount), td(person), td(remarks), td(pay), actionsCell(dup, del));
    return tr;
  }

  function mountFilter(hostId, options, key, allowEmpty, onUpdate) {
    const host = $(hostId);
    host.innerHTML = "";
    host.appendChild(
      combo(options, filters[key], (id) => {
        filters[key] = id;
        onUpdate();
      }, allowEmpty ? { allowEmpty: true, emptyLabel: t("all") } : {})
    );
  }

  function renderPivots() {
    if (!state) return;
    hideCombo();
    const months = viewMonths().map((m) => ({ id: m, name: monthLabel(m) }));
    const periodLabel = $("fy-line").textContent || `${formatIso(periodFrom())} – ${formatIso(periodTo())}`;
    const years = periodLabel ? [{ id: periodLabel, name: periodLabel }] : [];
    const poojas = (state.poojas || []).map(itemOption);
    const items = (state.expenseItems || []).map(itemOption);
    if (!filters.month && months.length) filters.month = months[months.length - 1].id;
    if (!filters.year && years.length) filters.year = years[years.length - 1].id;
    if (months.length && !months.some((m) => m.id === filters.month)) filters.month = months[months.length - 1].id;
    if (years.length && !years.some((y) => y.id === filters.year)) filters.year = years[years.length - 1].id;
    mountFilter("flt-month", months, "month", false, renderMonthPivot);
    mountFilter("flt-year", years, "year", false, renderYearPivot);
    mountFilter("flt-pooja", poojas, "pooja", true, renderMonthPivot);
    mountFilter("flt-expense", items, "expense", true, renderMonthPivot);
    mountFilter("flt-year-pooja", poojas, "yearPooja", true, renderYearPivot);
    mountFilter("flt-year-expense", items, "yearExpense", true, renderYearPivot);
    mountDayFilter();
    mountFilter("flt-day-pooja", poojas, "dayPooja", true, renderDayPivot);
    mountFilter("flt-day-expense", items, "dayExpense", true, renderDayPivot);
    renderMonthPivot();
    renderYearPivot();
    renderDayPivot();
  }

  // --- Daily pivot: every order and expense of one day -----------------------

  function viewDays() {
    const days = new Set();
    [...incomeRows(), ...(state.expenses || [])].forEach((r) => {
      const d = (r.date || "").slice(0, 10);
      if (d.length === 10 && inPeriod(d)) days.add(d);
    });
    return [...days].sort();
  }

  function dayLabel(iso) {
    const names = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
    const wd = new Date(iso + "T00:00:00Z").getUTCDay();
    return `${formatIso(iso)} · ${names[wd] || ""}`;
  }

  function dayOptions(days) {
    return days.map((d) => ({
      id: d,
      name: dayLabel(d),
      search: `${d} ${d.slice(8, 10)}/${d.slice(5, 7)}/${d.slice(0, 4)}`,
    }));
  }

  function mountDayFilter() {
    const days = viewDays();
    if (!days.includes(filters.day)) filters.day = days.length ? days[days.length - 1] : "";
    mountFilter("flt-day", dayOptions(days), "day", false, renderDayPivot);
  }

  function stepDay(delta) {
    if (!state) return;
    const days = viewDays();
    const at = days.indexOf(filters.day);
    const next = days[at + delta];
    if (at < 0 || !next) return;
    filters.day = next;
    hideCombo();
    mountDayFilter();
    renderDayPivot();
  }

  function isDonation(r) {
    return !!r && (state.donations || []).indexOf(r) >= 0;
  }

  function orderPeriodText(o) {
    const p = poojaById(o.poojaId);
    const freq = (p && p.frequency) || "day";
    const start = (o.periodStart || o.date || "").slice(0, 10);
    const end = (o.periodEnd || start).slice(0, 10);
    if (freq === "month") return start.length >= 7 ? monthLabel(start.slice(0, 7)) : "";
    if (freq === "year") return start.slice(0, 4);
    if (freq === "duration") return start && end ? `${formatIso(start)} – ${formatIso(end)}` : formatIso(start);
    return formatIso(start);
  }

  function renderDayPivot() {
    if (!state) return;
    const day = filters.day;
    const days = viewDays();
    const at = days.indexOf(day);
    $("day-prev").disabled = at <= 0;
    $("day-next").disabled = at < 0 || at >= days.length - 1;
    $("day-prev").title = t("prevDay");
    $("day-next").title = t("nextDay");
    $("day-empty").classList.toggle("hidden", !!days.length);
    if (!day) {
      ["day-boxes", "day-closing", "day-orders", "day-expenses", "day-order-count", "day-expense-count"].forEach((id) => {
        $(id).innerHTML = "";
      });
      return;
    }
    const pid = filters.dayPooja;
    const eid = filters.dayExpense;
    const { cash, bank } = openingAt(day);
    let cashIn = 0;
    let cashOut = 0;
    let bankIn = 0;
    let bankOut = 0;
    const dayOrders = incomeRows()
      .filter((o) => (o.date || "").slice(0, 10) === day)
      .sort((a, b) => Number(a.receiptNo || 0) - Number(b.receiptNo || 0));
    const dayExpenses = (state.expenses || []).filter((e) => (e.date || "").slice(0, 10) === day);
    dayOrders.forEach((o) => {
      const amt = Number(o.amount || 0);
      if (isBankMode(o.paymentMode)) bankIn += amt;
      else cashIn += amt;
    });
    dayExpenses.forEach((e) => {
      const amt = Number(e.amount || 0);
      if (isBankMode(e.paymentMode)) bankOut += amt;
      else cashOut += amt;
    });
    const box = {
      openingCash: cash,
      openingBank: bank,
      openingTotal: cash + bank,
      closingCash: cash + cashIn - cashOut,
      closingBank: bank + bankIn - bankOut,
      closingTotal: cash + cashIn - cashOut + bank + bankIn - bankOut,
    };
    const shownOrders = dayOrders.filter((o) => !pid || o.poojaId === pid); // a pooja filter hides donations
    const shownExpenses = dayExpenses.filter((e) => !eid || e.itemId === eid);
    const incTotal = shownOrders.reduce((a, o) => a + Number(o.amount || 0), 0);
    const expTotal = shownExpenses.reduce((a, e) => a + Number(e.amount || 0), 0);

    $("day-orders").innerHTML = shownOrders.length
      ? shownOrders.map((o) => `<tr>
          <td>${o.receiptNo ? esc(o.receiptNo) : "—"}</td>
          <td>${isDonation(o) ? esc(donationLabel() + (donationTypeById(o.typeId) ? " · " + displayName(donationTypeById(o.typeId)) : "")) : esc(displayName(poojaById(o.poojaId)))}</td>
          <td>${isDonation(o) ? "" : esc(orderPeriodText(o))}</td>
          <td>${esc(personView(o.name, o.nameMl))}</td>
          <td>${esc(vocab(o.nakshathra || ""))}</td>
          <td>${esc(vocab(o.paymentMode || "Cash"))}</td>
          <td>${money(o.amount)}</td></tr>`).join("") +
        `<tr class="total"><td colspan="6">${t("total")}</td><td>${money(incTotal)}</td></tr>`
      : `<tr><td colspan="7" class="muted">${t("noRows")}</td></tr>`;
    $("day-expenses").innerHTML = shownExpenses.length
      ? shownExpenses.map((e) => `<tr>
          <td>${esc(displayName(itemById(e.itemId)))}</td>
          <td>${esc(personView(e.person, e.personMl))}</td>
          <td>${esc(e.remarks || "")}</td>
          <td>${esc(vocab(e.paymentMode || "Cash"))}</td>
          <td>${money(e.amount)}</td></tr>`).join("") +
        `<tr class="total"><td colspan="4">${t("total")}</td><td>${money(expTotal)}</td></tr>`
      : `<tr><td colspan="5" class="muted">${t("noRows")}</td></tr>`;
    $("day-order-count").textContent = `(${shownOrders.length})`;
    $("day-expense-count").textContent = `(${shownExpenses.length})`;
    setOpening($("day-boxes"), box);
    setClosing($("day-closing"), box, incTotal, expTotal);
  }

  function viewMonths() {
    const df = periodFrom();
    const dt = periodTo();
    let first = df ? df.slice(0, 7) : "";
    let last = first;
    [...incomeRows(), ...(state.expenses || [])].forEach((r) => {
      const d = (r.date || "").slice(0, 10);
      if (d.length < 10 || !inPeriod(d)) return;
      if (!first || d.slice(0, 7) < first) first = d.slice(0, 7);
      if (d.slice(0, 7) > last) last = d.slice(0, 7);
    });
    if (!first) return [];
    if (dt && dt.slice(0, 7) < last) last = dt.slice(0, 7);
    const out = [];
    let y = Number(first.slice(0, 4));
    let m = Number(first.slice(5, 7));
    for (let guard = 0; guard < 1200; guard += 1) {
      const key = `${String(y).padStart(4, "0")}-${String(m).padStart(2, "0")}`;
      if (key > last) break;
      out.push(key);
      m += 1;
      if (m === 13) {
        y += 1;
        m = 1;
      }
    }
    return out;
  }

  function monthFlowInPeriod(ym) {
    let cashIn = 0;
    let cashOut = 0;
    let bankIn = 0;
    let bankOut = 0;
    let income = 0;
    let expense = 0;
    incomeRows().forEach((o) => {
      const d = (o.date || "").slice(0, 10);
      if (d.slice(0, 7) !== ym || !inPeriod(d)) return;
      const amt = Number(o.amount || 0);
      income += amt;
      if (isBankMode(o.paymentMode)) bankIn += amt;
      else cashIn += amt;
    });
    (state.expenses || []).forEach((e) => {
      const d = (e.date || "").slice(0, 10);
      if (d.slice(0, 7) !== ym || !inPeriod(d)) return;
      const amt = Number(e.amount || 0);
      expense += amt;
      if (isBankMode(e.paymentMode)) bankOut += amt;
      else cashOut += amt;
    });
    return { cashIn, cashOut, bankIn, bankOut, income, expense };
  }

  function localMonthBox(ym) {
    const df = periodFrom();
    let asOf = df && ym === df.slice(0, 7) ? df : `${ym}-01`;
    if (df && asOf < df) asOf = df;
    const { cash, bank } = openingAt(asOf);
    const f = monthFlowInPeriod(ym);
    return {
      openingCash: cash,
      openingBank: bank,
      openingTotal: cash + bank,
      income: f.income,
      expense: f.expense,
      closingCash: cash + f.cashIn - f.cashOut,
      closingBank: bank + f.bankIn - f.bankOut,
      closingTotal: cash + f.cashIn - f.cashOut + bank + f.bankIn - f.bankOut,
    };
  }

  function localPeriodBox() {
    const { cash, bank } = openingAt(periodFrom());
    let cashIn = 0;
    let cashOut = 0;
    let bankIn = 0;
    let bankOut = 0;
    let income = 0;
    let expense = 0;
    incomeRows().forEach((o) => {
      if (!inPeriod(o.date)) return;
      const amt = Number(o.amount || 0);
      income += amt;
      if (isBankMode(o.paymentMode)) bankIn += amt;
      else cashIn += amt;
    });
    (state.expenses || []).forEach((e) => {
      if (!inPeriod(e.date)) return;
      const amt = Number(e.amount || 0);
      expense += amt;
      if (isBankMode(e.paymentMode)) bankOut += amt;
      else cashOut += amt;
    });
    return {
      openingCash: cash,
      openingBank: bank,
      openingTotal: cash + bank,
      income,
      expense,
      closingCash: cash + cashIn - cashOut,
      closingBank: bank + bankIn - bankOut,
      closingTotal: cash + cashIn - cashOut + bank + bankIn - bankOut,
    };
  }

  function monthLabel(ym) {
    const names = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
    const [y, m] = ym.split("-");
    return `${names[Number(m) - 1]}-${String(y).slice(2)}`;
  }

  function money(n) {
    return Number(n || 0).toLocaleString("en-IN", { maximumFractionDigits: 2 });
  }

  function setOpening(el, box) {
    el.innerHTML = `
      <div class="box"><h4>${t("openingCash")}</h4><div class="n">${money(box.openingCash)}</div></div>
      <div class="box"><h4>${t("openingBank")}</h4><div class="n">${money(box.openingBank)}</div></div>
      <div class="box"><h4>${t("opening")}</h4><div class="n">${money(box.openingTotal)}</div></div>`;
  }

  function setClosing(el, box, income, expense) {
    el.innerHTML = `
      <div class="box"><h4>${t("income")}</h4><div class="n">${money(income)}</div></div>
      <div class="box"><h4>${t("expenses")}</h4><div class="n">${money(expense)}</div></div>
      <div class="box green"><h4>${t("closingCash")}</h4><div class="n">${money(box.closingCash)}</div></div>
      <div class="box green"><h4>${t("closingBank")}</h4><div class="n">${money(box.closingBank)}</div></div>
      <div class="box green"><h4>${t("closing")}</h4><div class="n">${money(box.closingTotal)}</div></div>`;
  }

  function fillTable(body, rows) {
    const total = rows.reduce((a, r) => [a[0] + r[1], a[1] + r[2]], [0, 0]);
    body.innerHTML = rows.length
      ? rows.map((r) => `<tr><td>${esc(r[0])}</td><td>${r[1]}</td><td>${money(r[2])}</td></tr>`).join("") +
        `<tr class="total"><td>${t("total")}</td><td>${total[0]}</td><td>${money(total[1])}</td></tr>`
      : `<tr><td colspan="3" class="muted">${t("noRows")}</td></tr>`;
  }
  function esc(v) {
    return String(v == null ? "" : v).replace(/[&<>"]/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
  }

  function renderMonthPivot() {
    if (!state) return;
    const ym = filters.month;
    const pid = filters.pooja;
    const eid = filters.expense;
    if (!ym) {
      $("month-boxes").innerHTML = "";
      $("month-closing").innerHTML = "";
      $("month-income").innerHTML = "";
      $("month-expense").innerHTML = "";
      return;
    }
    const box = localMonthBox(ym);
    const incRows = [];
    let incTotal = 0;
    (state.poojas || []).forEach((p) => {
      if (pid && p.id !== pid) return;
      let amt = 0;
      let cnt = 0;
      (state.orders || []).forEach((o) => {
        if (o.poojaId === p.id && (o.date || "").slice(0, 7) === ym && inPeriod(o.date)) {
          amt += Number(o.amount || 0);
          cnt += 1;
        }
      });
      incRows.push([displayName(p), cnt, amt]);
      incTotal += amt;
    });
    if (!pid) {
      donationPivotRows((d) => (d.date || "").slice(0, 7) === ym && inPeriod(d.date)).forEach((r) => {
        incRows.push(r);
        incTotal += r[2];
      });
    }
    const expRows = [];
    let expTotal = 0;
    (state.expenseItems || []).forEach((it) => {
      if (eid && it.id !== eid) return;
      let amt = 0;
      let cnt = 0;
      (state.expenses || []).forEach((e) => {
        if (e.itemId === it.id && (e.date || "").slice(0, 7) === ym && inPeriod(e.date)) {
          amt += Number(e.amount || 0);
          cnt += 1;
        }
      });
      expRows.push([displayName(it), cnt, amt]);
      expTotal += amt;
    });
    setOpening($("month-boxes"), box);
    setClosing($("month-closing"), box, incTotal, expTotal);
    fillTable($("month-income"), incRows);
    fillTable($("month-expense"), expRows);
  }

  function renderYearPivot() {
    if (!state) return;
    const pid = filters.yearPooja;
    const eid = filters.yearExpense;
    const box = localPeriodBox();
    const incRows = [];
    let incTotal = 0;
    (state.poojas || []).forEach((p) => {
      if (pid && p.id !== pid) return;
      let amt = 0;
      let cnt = 0;
      (state.orders || []).forEach((o) => {
        if (o.poojaId === p.id && inPeriod(o.date)) {
          amt += Number(o.amount || 0);
          cnt += 1;
        }
      });
      incRows.push([displayName(p), cnt, amt]);
      incTotal += amt;
    });
    if (!pid) {
      donationPivotRows((d) => inPeriod(d.date)).forEach((r) => {
        incRows.push(r);
        incTotal += r[2];
      });
    }
    const expRows = [];
    let expTotal = 0;
    (state.expenseItems || []).forEach((it) => {
      if (eid && it.id !== eid) return;
      let amt = 0;
      let cnt = 0;
      (state.expenses || []).forEach((e) => {
        if (e.itemId === it.id && inPeriod(e.date)) {
          amt += Number(e.amount || 0);
          cnt += 1;
        }
      });
      expRows.push([displayName(it), cnt, amt]);
      expTotal += amt;
    });
    setOpening($("year-boxes"), box);
    setClosing($("year-closing"), box, incTotal, expTotal);
    fillTable($("year-income"), incRows);
    fillTable($("year-expense"), expRows);
  }

  function renderAll() {
    if (!state) return;
    ensureMlNames();
    applyI18n();
    $("set-from").value = state.settings.dateFrom || "";
    $("set-to").value = state.settings.dateTo || "";
    paintOpening();
    sortMasters();
    renderPoojas();
    renderItems();
    renderDonationTypes();
    renderScoped();
    renderPivots();
    mountLang();
    const err = orderSaveError();
    if (err) {
      showBanner(err, true);
      setSaveChip("");
    }
  }

  function showApp() {
    $("setup-screen").classList.add("hidden");
    $("app").classList.remove("hidden");
    renderAll();
  }

  document.querySelectorAll(".tab").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".tab").forEach((b) => b.classList.remove("on"));
      document.querySelectorAll(".panel").forEach((p) => p.classList.remove("on"));
      btn.classList.add("on");
      document.getElementById("tab-" + btn.dataset.tab).classList.add("on");
      if (btn.dataset.tab === "pivots") renderPivots();
    });
  });

  function focusNewRow(bodyId, id) {
    const tr = document.querySelector(`#${bodyId} tr[data-id="${id}"]`);
    if (!tr) return;
    tr.scrollIntoView({ block: "center" });
    tr.classList.add("row-new");
    setTimeout(() => tr.classList.remove("row-new"), 1600);
    const first = tr.querySelector("input[data-person], input:not([type]), input[type='text']");
    return first;
  }

  $("add-pooja").addEventListener("click", () => {
    const en = "New pooja";
    const id = uid();
    state.poojas.push({
      id,
      name: en,
      nameMl: autoMl(en),
      frequency: "day",
      price: 0,
      variable: true,
      duplicatesAllowed: true,
    });
    scheduleSave();
    sortMasters();
    renderPoojas();
    const nameInput = focusNewRow("pooja-body", id);
    if (nameInput) {
      nameInput.focus();
      nameInput.select();
    }
  });
  $("add-dtype").addEventListener("click", () => {
    const en = t("newDonationType");
    const id = uid();
    if (!state.donationTypes) state.donationTypes = [];
    state.donationTypes.push({ id, name: "New donation type", nameMl: autoMl("New donation type") });
    scheduleSave();
    sortMasters();
    renderDonationTypes();
    const nameInput = focusNewRow("dtype-body", id);
    if (nameInput) {
      nameInput.focus();
      nameInput.select();
    }
  });
  $("add-item").addEventListener("click", () => {
    const en = "New expense";
    const id = uid();
    state.expenseItems.push({ id, name: en, nameMl: autoMl(en), price: 0, variable: true });
    scheduleSave();
    sortMasters();
    renderItems();
    const nameInput = focusNewRow("item-body", id);
    if (nameInput) {
      nameInput.focus();
      nameInput.select();
    }
  });
  $("add-order").addEventListener("click", () => {
    if (scope.orders !== "daily") return;
    const day = workDay();
    const first = (state.poojas || [])[0];
    const id = uid();
    state.orders.push({
      id,
      date: day,
      poojaId: (first && first.id) || "",
      periodStart: day,
      periodEnd: day,
      amount: first ? Number(first.price || 0) : 0,
      name: "",
      nameMl: "",
      nakshathra: "",
      paymentMode: "Cash",
      refNumber: "",
      receiptNo: 0,
    });
    scheduleSave();
    renderOrders();
    focusNewRow("order-body", id);
  });
  $("add-donation").addEventListener("click", () => {
    if (scope.donations !== "daily") return;
    const day = workDay();
    const id = uid();
    if (!state.donations) state.donations = [];
    state.donations.push({
      id,
      date: day,
      typeId: ((state.donationTypes || [])[0] || {}).id || "",
      amount: 0,
      name: "",
      nameMl: "",
      nakshathra: "",
      paymentMode: "Cash",
      refNumber: "",
      remarks: "",
      receiptNo: 0,
    });
    scheduleSave();
    renderDonations();
    focusNewRow("donation-body", id);
  });
  $("add-expense").addEventListener("click", () => {
    if (scope.expenses !== "daily") return;
    const day = workDay();
    const it = (state.expenseItems || [])[0];
    const id = uid();
    state.expenses.push({
      id,
      date: day,
      itemId: it ? it.id : "",
      amount: it && !it.variable ? it.price : 0,
      person: "",
      personMl: "",
      remarks: "",
      paymentMode: "Cash",
    });
    scheduleSave();
    renderExpenses();
    focusNewRow("expense-body", id);
  });

  [["cash", "set-cash"], ["bank", "set-bank"]].forEach(([field, id]) => {
    $(id).addEventListener("dblclick", () => {
      if (!state || !$(id).readOnly) return;
      openingUnlocked[field] = true;
      paintOpening();
      $(id).focus();
      $(id).select();
    });
    $(id).addEventListener("blur", () => {
      openingUnlocked[field] = false;
      paintOpening();
    });
  });
  $("set-cash").addEventListener("change", () => {
    if (!cashEditable() && !openingUnlocked.cash) {
      paintOpening();
      return;
    }
    setPeriodOpeningField("cash", $("set-cash").value);
    scheduleSave();
    paintOpening();
    renderPivots();
  });
  $("set-bank").addEventListener("change", () => {
    if (!bankEditable() && !openingUnlocked.bank) {
      paintOpening();
      return;
    }
    setPeriodOpeningField("bank", $("set-bank").value);
    scheduleSave();
    paintOpening();
    renderPivots();
  });
  ["set-from", "set-to"].forEach((id) => {
    $(id).addEventListener("change", () => {
      state.settings.dateFrom = $("set-from").value;
      state.settings.dateTo = $("set-to").value;
      if (state.settings.dateFrom && state.settings.dateTo && state.settings.dateTo < state.settings.dateFrom) {
        state.settings.dateTo = state.settings.dateFrom;
        $("set-to").value = state.settings.dateFrom;
      }
      applyI18n();
      paintOpening();
      renderScoped();
      renderPivots();
      scheduleSave();
    });
  });

  (function bindTempleTitle() {
    const title = $("temple-title");
    if (!title) return;
    function finishEdit() {
      if (!state || !title.isContentEditable) return;
      title.contentEditable = "false";
      title.classList.remove("editing");
      commitPerson(state.settings, "templeName", (title.textContent || "").trim());
      paintTemple();
      scheduleSave();
    }
    title.addEventListener("dblclick", (ev) => {
      if (!state) return;
      ev.preventDefault();
      const raw = (state.settings.templeName || "").trim();
      title.contentEditable = "true";
      title.classList.add("editing");
      title.textContent = raw ? personLabel(raw) : "";
      title.focus();
      const range = document.createRange();
      range.selectNodeContents(title);
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(range);
    });
    title.addEventListener("keydown", (ev) => {
      if (!title.isContentEditable) return;
      if (ev.key === "Enter") {
        ev.preventDefault();
        title.blur();
      } else if (ev.key === "Escape") {
        ev.preventDefault();
        title.contentEditable = "false";
        title.classList.remove("editing");
        paintTemple();
      }
    });
    title.addEventListener("blur", finishEdit);
  })();

  // --- Busy overlay: while an export / combine runs nothing can be edited, so a half-finished
  // edit can never end up in the file. The shield is instant; the spinner only appears if the
  // job takes longer than a moment.
  let busyDepth = 0;
  let busyTimer = null;
  function busyStart(text) {
    busyDepth += 1;
    if (busyDepth > 1) return;
    hideCombo();
    if (document.activeElement && document.activeElement.blur) document.activeElement.blur();
    $("busy-text").textContent = text;
    $("busy-screen").classList.remove("show", "hidden");
    $("app").inert = true;
    busyTimer = setTimeout(() => $("busy-screen").classList.add("show"), 250);
  }
  function busyEnd() {
    busyDepth = Math.max(0, busyDepth - 1);
    if (busyDepth) return;
    clearTimeout(busyTimer);
    $("busy-screen").classList.remove("show");
    $("busy-screen").classList.add("hidden");
    $("app").inert = false;
  }

  // Let pending field edits (blur handlers) land, then make sure the server holds them.
  async function flushEdits() {
    await new Promise((r) => setTimeout(r, 0));
    if (dirty || saveRunning || saveQueued) return saveNow();
    return true;
  }

  window.__templeFlush = () => flushEdits(); // called by the app window just before it closes

  $("btn-export").addEventListener("click", async () => {
    if (blocked || !state) return;
    busyStart(t("exporting"));
    try {
      if (!(await flushEdits())) throw new Error($("banner").textContent || t("notSavedExport"));
      const res = await fetch("/api/export");
      if (!res.ok) throw new Error("Export failed");
      const blob = await res.blob();
      const dispo = res.headers.get("Content-Disposition") || "";
      const m = dispo.match(/filename="([^"]+)"/);
      if (window.pywebview && window.pywebview.api && window.pywebview.api.save_copy) {
        // App-window mode: the server already wrote the file to data/exports; ask where to save a copy.
        const saved = await window.pywebview.api.save_copy(m ? m[1] : "Temple_Export.xlsx");
        if (saved) showBanner(t("exported"));
        return;
      }
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = m ? m[1] : "Temple_Export.xlsx";
      a.click();
      setTimeout(() => URL.revokeObjectURL(a.href), 4000);
      showBanner(t("exported"));
    } catch (err) {
      showBanner(err.message, true);
    } finally {
      busyEnd();
    }
  });

  // Links that must open in the real browser when running in the app window.
  document.addEventListener("click", (e) => {
    const a = e.target.closest && e.target.closest("a[target=_blank]");
    if (a && window.pywebview && window.pywebview.api && window.pywebview.api.open_url) {
      e.preventDefault();
      window.pywebview.api.open_url(a.href);
    }
  });

  // --- Combine Data ------------------------------------------------------------------------
  function showCombineScreen(confirm) {
    $("combine-screen").classList.remove("hidden");
    $("combine-confirm").classList.toggle("hidden", !confirm);
    $("combine-result").classList.toggle("hidden", confirm);
  }
  $("btn-combine").addEventListener("click", () => {
    if (blocked || !state) return;
    showCombineScreen(true);
  });
  $("combine-cancel").addEventListener("click", () => $("combine-screen").classList.add("hidden"));
  $("combine-close").addEventListener("click", () => $("combine-screen").classList.add("hidden"));

  function combineResult(ok, title, nodes) {
    const head = $("combine-result-title");
    head.textContent = title;
    head.className = "combine-result-title " + (ok ? "ok" : "bad");
    const body = $("combine-result-body");
    body.innerHTML = "";
    nodes.forEach((n) => body.appendChild(n));
    showCombineScreen(false);
  }

  function failTable(list) {
    const table = document.createElement("table");
    table.className = "fail-list";
    table.innerHTML = `<thead><tr><th>${esc(t("checkCol"))}</th><th>${esc(t("hereCol"))}</th><th>${esc(t("otherCol"))}</th></tr></thead>`;
    const tb = document.createElement("tbody");
    list.forEach((f) => {
      const tr = document.createElement("tr");
      tr.innerHTML = `<td>${esc(f.check)}</td><td>${esc(f.here)}</td><td>${esc(f.other)}</td>`;
      tb.appendChild(tr);
    });
    table.appendChild(tb);
    return table;
  }

  $("file-combine").addEventListener("change", async () => {
    const input = $("file-combine");
    const file = input.files && input.files[0];
    input.value = "";
    if (!file) return;
    $("combine-screen").classList.add("hidden");
    busyStart(t("combining"));
    try {
      if (!(await flushEdits())) {
        combineResult(false, t("combineBad"), [failTable([{ check: "Current books", here: $("banner").textContent || t("notSavedExport"), other: "" }])]);
        return;
      }
      const fd = new FormData();
      fd.append("file", file, file.name);
      const res = await fetch("/api/combine", { method: "POST", body: fd });
      const data = await res.json();
      if (!res.ok) throw new Error(data.error || res.statusText);
      if (!data.ok) {
        combineResult(false, t("combineBad"), [failTable(data.incompatible || [])]);
        return;
      }
      applyPayload(data, { fromImport: true });
      dirty = false;
      renderAll();
      const sm = data.summary || {};
      const ul = document.createElement("ul");
      ul.className = "combine-sum";
      [
        `Orders added: ${sm.orders || 0}`,
        `Donations added: ${sm.donations || 0}`,
        sm.newDonationTypes ? `New donation types: ${sm.newDonationTypes}` : "",
        `Expenses added: ${sm.expenses || 0}`,
        `New poojas: ${sm.newPoojas || 0} · new expense items: ${sm.newItems || 0}`,
        sm.renumbered ? `Receipt numbers reassigned (clash): ${sm.renumbered}` : "",
        `Backup saved: ${(data.backup || []).join(", ")}`,
      ].filter(Boolean).forEach((line) => {
        const li = document.createElement("li");
        li.textContent = line;
        ul.appendChild(li);
      });
      combineResult(true, t("combineOk"), [ul]);
    } catch (err) {
      combineResult(false, t("combineBad"), [failTable([{ check: "Combine", here: "", other: err.message }])]);
    } finally {
      busyEnd();
    }
  });

  // --- On-screen Malayalam keyboard ----------------------------------------------------------
  // Lets people fix a wrong English -> Malayalam conversion (pooja, expense item, devotee name)
  // without a Malayalam input method. Keys type into the field that was focused last.
  const KBD_LAYOUT = [
    ["vowel", "അ ആ ഇ ഈ ഉ ഊ ഋ എ ഏ ഐ ഒ ഓ ഔ"],
    ["sign", "ാ ി ീ ു ൂ ൃ െ േ ൈ ൊ ോ ൗ ് ം ഃ"],
    ["cons", "ക ഖ ഗ ഘ ങ ച ഛ ജ ഝ ഞ ട ഠ ഡ ഢ ണ ത ഥ ദ ധ ന പ ഫ ബ ഭ മ യ ര ല വ ശ ഷ സ ഹ ള ഴ റ"],
    ["cons", "ൺ ൻ ർ ൽ ൾ"],
    ["cons", "ക്ക ങ്ങ ങ്ക ച്ച ഞ്ച ഞ്ഞ ട്ട ണ്ട ണ്ണ ത്ത ന്ത ന്ദ ന്ന പ്പ മ്പ മ്മ യ്യ ല്ല ള്ള വ്വ ശ്ശ സ്സ റ്റ ക്ഷ ജ്ഞ ന്റ ശ്ര ത്ര ക്ര പ്ര"],
    ["cons", "൦ ൧ ൨ ൩ ൪ ൫ ൬ ൭ ൮ ൯"],
  ];
  let kbdTarget = null;
  function kbdLabelFor(el) {
    const td = el.closest && el.closest("td");
    if (el.id === "temple-title") return t("templeName");
    if (td && td.parentElement) {
      const idx = [...td.parentElement.children].indexOf(td);
      const th = td.closest("table") && td.closest("table").querySelectorAll("thead th")[idx];
      if (th) return th.textContent.trim();
    }
    return el.placeholder || "";
  }
  function kbdEditable(el) {
    if (!el || el.nodeType !== 1) return false;
    if (el.id === "temple-title") return el.isContentEditable;
    if (el.tagName !== "INPUT") return false;
    if (el.getAttribute("role") === "combobox") return false;
    return el.type === "text" || el.type === "";
  }
  document.addEventListener("focusin", (ev) => {
    if (kbdEditable(ev.target)) {
      kbdTarget = ev.target;
      $("kbd-target").textContent = kbdLabelFor(ev.target);
    }
  });
  function kbdType(ch) {
    const el = kbdTarget;
    if (!el || !document.contains(el)) {
      $("kbd-target").textContent = t("kbdPick");
      return;
    }
    el.focus();
    if (el.id === "temple-title") {
      document.execCommand("insertText", false, ch);
      return;
    }
    const start = el.selectionStart == null ? el.value.length : el.selectionStart;
    const end = el.selectionEnd == null ? start : el.selectionEnd;
    el.setRangeText(ch, start, end, "end");
    el.dispatchEvent(new Event("input", { bubbles: true }));
  }
  function kbdBackspace() {
    const el = kbdTarget;
    if (!el || !document.contains(el)) return;
    el.focus();
    if (el.id === "temple-title") {
      document.execCommand("delete");
      return;
    }
    const start = el.selectionStart == null ? el.value.length : el.selectionStart;
    const end = el.selectionEnd == null ? start : el.selectionEnd;
    if (start !== end) el.setRangeText("", start, end, "end");
    else if (start > 0) el.setRangeText("", start - 1, start, "end");
    el.dispatchEvent(new Event("input", { bubbles: true }));
  }
  function buildKeyboard() {
    const host = $("kbd-keys");
    host.innerHTML = "";
    const key = (label, cls, fn, shown) => {
      const b = document.createElement("button");
      b.type = "button";
      b.textContent = shown || label;
      if (cls) b.className = cls;
      b.addEventListener("mousedown", (e) => e.preventDefault());
      b.addEventListener("click", () => fn(label));
      host.appendChild(b);
    };
    KBD_LAYOUT.forEach(([kind, chars], i) => {
      chars.split(" ").forEach((c) => key(c, kind === "sign" ? "sign" : "", kbdType, kind === "sign" && c !== "ം" && c !== "ഃ" && c !== "്" ? "◌" + c : kind === "sign" ? "◌" + c : c));
      const gap = document.createElement("span");
      gap.className = "gap";
      host.appendChild(gap);
    });
    key("\u200c", "wide", kbdType, "ZWNJ");
    key("\u200d", "wide", kbdType, "ZWJ");
    key(" ", "wide", kbdType, "Space");
    key("", "wide", kbdBackspace, "⌫ Back");
    key("", "wide", () => {
      if (kbdTarget && document.contains(kbdTarget) && kbdTarget.id !== "temple-title") {
        kbdTarget.value = "";
        kbdTarget.dispatchEvent(new Event("input", { bubbles: true }));
        kbdTarget.dispatchEvent(new Event("change", { bubbles: true }));
        kbdTarget.focus();
      }
    }, "Clear");
  }
  function toggleKeyboard(open) {
    const kb = $("ml-kbd");
    const on = open == null ? kb.classList.contains("hidden") : open;
    if (on && !$("kbd-keys").children.length) buildKeyboard();
    kb.classList.toggle("hidden", !on);
    document.body.classList.toggle("kbd-open", on);
    $("btn-ml-kbd").setAttribute("aria-pressed", on ? "true" : "false");
    if (on && !kbdTarget) $("kbd-target").textContent = t("kbdPick");
  }
  $("btn-ml-kbd").addEventListener("mousedown", (e) => e.preventDefault());
  $("btn-ml-kbd").addEventListener("click", () => toggleKeyboard());
  $("kbd-close").addEventListener("click", () => toggleKeyboard(false));

  $("btn-quit").addEventListener("click", async () => {
    await saveNow();
    try {
      await api("/api/quit", { method: "POST" });
    } catch (_) {}
    document.body.innerHTML = "<p style='padding:2rem;font-family:sans-serif'>" + t("quitMsg") + "</p>";
  });

  function showStartForm() {
    $("setup-screen").classList.add("hidden");
    $("app").classList.add("hidden");
    $("start-error").textContent = "";
    applyI18n();
    const { cash, bank } = openingAt(periodFrom());
    $("start-temple").value = personLabel(state.settings.templeName || "");
    $("start-from").value = periodFrom();
    $("start-to").value = periodTo();
    $("start-cash").value = cash;
    $("start-bank").value = bank;
    $("start-screen").classList.remove("hidden");
    $("start-temple").focus();
  }
  $("start-form").addEventListener("submit", async (ev) => {
    ev.preventDefault();
    const from = $("start-from").value;
    const to = $("start-to").value;
    if (!from) {
      $("start-error").textContent = t("startNeedFrom");
      return;
    }
    if (to && to < from) {
      $("start-error").textContent = t("startBadTo");
      return;
    }
    const st = state.settings;
    st.templeName = storePerson($("start-temple").value);
    st.dateFrom = from;
    st.dateTo = to;
    st.fyStart = from;
    st.openingCash = Number($("start-cash").value || 0);
    st.openingBank = Number($("start-bank").value || 0);
    st.periodOpenings = {};
    if (!(await saveNow())) {
      $("start-error").textContent = $("banner").textContent || "";
      return;
    }
    $("start-screen").classList.add("hidden");
    showApp();
  });

  $("btn-create").addEventListener("click", async () => {
    try {
      applyPayload(await api("/api/create", { method: "POST" }));
      showStartForm();
    } catch (err) {
      $("setup-error").textContent = err.message;
    }
  });

  async function upload(input, path) {
    const file = input.files && input.files[0];
    input.value = "";
    if (!file) return;
    const fd = new FormData();
    fd.append("file", file, file.name);
    try {
      applyPayload(await api(path, { method: "POST", body: fd }), { fromImport: true });
      showStartForm();
      showBanner(t("loadedExcel"));
    } catch (err) {
      if ($("setup-screen").classList.contains("hidden")) showBanner(err.message, true);
      else $("setup-error").textContent = err.message;
    }
  }
  $("file-import").addEventListener("change", () => upload($("file-import"), "/api/import"));
  $("file-open-another").addEventListener("change", () => {
    if (!confirm(t("openConfirm"))) return;
    upload($("file-open-another"), "/api/open-another");
  });

  function showPivotView(which) {
    hideCombo();
    [["daily", "pivot-day-view"], ["monthly", "pivot-month-view"], ["yearly", "pivot-year-view"]].forEach(([key, view]) => {
      $("pivot-" + key).classList.toggle("primary", key === which);
      $(view).classList.toggle("hidden", key !== which);
    });
  }
  $("pivot-daily").addEventListener("click", () => showPivotView("daily"));
  $("pivot-monthly").addEventListener("click", () => showPivotView("monthly"));
  $("pivot-yearly").addEventListener("click", () => showPivotView("yearly"));
  $("day-prev").addEventListener("click", () => stepDay(-1));
  $("day-next").addEventListener("click", () => stepDay(1));

  window.addEventListener("focus", async () => {
    if (blocked || !state || dirty || saveRunning || saveQueued) return;
    try {
      const data = await api("/api/reload-excel", { method: "POST" });
      if (data.changed) {
        applyPayload(data);
        renderAll();
        showBanner(t("loadedFromExcel"));
      }
    } catch (_) {}
  });

  let licenceInfo = null;
  function renderLicenceStatus() {
    const box = $("licence-status");
    if (licenceInfo && licenceInfo.activated) {
      const when = (licenceInfo.issuedAt || "").slice(0, 10);
      box.textContent = `${t("licenceActive")}: ${t("licenceIdLabel")} ${licenceInfo.licenceId || "-"}${when ? ` (${t("licenceIssued")} ${when})` : ""}`;
      box.classList.remove("hidden");
    } else {
      box.classList.add("hidden");
    }
    if (licenceInfo && licenceInfo.configured === false) $("activate-error").textContent = t("licenceNotConfigured");
  }
  async function showActivateScreen(asInfo) {
    if (!asInfo) $("app").classList.add("hidden");
    $("setup-screen").classList.add("hidden");
    $("activate-screen").classList.remove("hidden");
    $("btn-licence-close").classList.toggle("hidden", !asInfo);
    try {
      const data = await fetch("/api/bootstrap").then((r) => r.json());
      $("device-id").textContent = data.deviceId || "";
      if (data.licence && data.licence.buyUrl) $("btn-buy").href = data.licence.buyUrl;
      licenceInfo = data.licence || null;
      renderLicenceStatus();
      showVersion(data.version || "");
    } catch (_) {}
  }
  async function boot() {
    if (blocked) return;
    applyI18n();
    const data = await api("/api/bootstrap");
    licenceInfo = data.licence || null;
    if (!data.activated) {
      $("activate-key").value = "";
      $("activate-error").textContent = "";
      await showActivateScreen();
      return;
    }
    $("activate-screen").classList.add("hidden");
    applyPayload(data);
    if (data.setup) $("setup-screen").classList.remove("hidden");
    else showApp();
  }
  async function submitActivate() {
    $("activate-error").textContent = "";
    try {
      await api("/api/activate", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ key: ($("activate-key").value || "").trim() }),
      });
      $("activate-screen").classList.add("hidden");
      await boot();
    } catch (err) {
      $("activate-error").textContent = err.message || t("activateBad");
    }
  }
  $("btn-activate").addEventListener("click", () => submitActivate());
  $("btn-licence").addEventListener("click", () => {
    $("activate-key").value = "";
    $("activate-error").textContent = "";
    showActivateScreen(true);
  });
  $("btn-licence-close").addEventListener("click", () => $("activate-screen").classList.add("hidden"));
  $("btn-copy-device").addEventListener("click", async () => {
    const text = $("device-id").textContent || "";
    try {
      await navigator.clipboard.writeText(text);
    } catch (_) {
      const range = document.createRange();
      range.selectNodeContents($("device-id"));
      const sel = window.getSelection();
      sel.removeAllRanges();
      sel.addRange(range);
      try { document.execCommand("copy"); } catch (__) {}
    }
    const btn = $("btn-copy-device");
    const old = btn.textContent;
    btn.textContent = t("copiedId");
    setTimeout(() => { btn.textContent = old; }, 1500);
  });
  $("file-licence").addEventListener("change", async () => {
    const input = $("file-licence");
    const file = input.files && input.files[0];
    input.value = "";
    if (!file) return;
    $("activate-key").value = (await file.text()).trim();
    submitActivate();
  });
  $("activate-key").addEventListener("keydown", (ev) => {
    if (ev.key === "Enter" && (ev.ctrlKey || ev.metaKey)) {
      ev.preventDefault();
      submitActivate();
    }
  });
  boot().catch((err) => {
    $("activate-screen").classList.remove("hidden");
    $("activate-error").textContent = err.message;
  });
})();
