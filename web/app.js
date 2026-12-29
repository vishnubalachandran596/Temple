(() => {
  const $ = (id) => document.getElementById(id);

  const channel = new BroadcastChannel("temple-accounts");
  let blocked = false;
  channel.addEventListener("message", (ev) => {
    if (ev.data === "claim") channel.postMessage("busy");
    if (ev.data === "busy") {
      // Optional bypass for automation (localStorage temple-ignore-busy=1).
      try {
        if (localStorage.getItem("temple-ignore-busy") === "1") return;
      } catch (_) {}
      blocked = true;
      $("lock-screen").classList.remove("hidden");
      $("setup-screen").classList.add("hidden");
      $("app").classList.add("hidden");
    }
  });
  channel.postMessage("claim");

  let state = null;
  let meta = { nakshathras: [], paymentModes: [], frequencies: [] };
  let pivots = null;
  let saveTimer = null;
  let dirty = false;
  let editSeq = 0;
  let saveFlight = 0;
  const filters = { month: "", year: "", day: "", periodFrom: "", periodTo: "", pivotMode: "monthly" };
  const entryView = { mode: "day", day: "", month: "", year: "" };
  let activeSection = "income";
  let activeGroup = "poojas";
  let activeTab = "poojas";
  let modalAction = null;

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
      close: "Close",
      combineData: "Combine Data",
      combineBody: "This combines a second Temple Accounts Excel file with the books open now: its orders and expenses are added to these. The two files must have the same date range and the same opening balances.",
      combineWarn: "This action is not reversible. A backup is taken first, and the current state is saved before combining.",
      combineChoose: "Choose Excel and combine",
      cancel: "Cancel",
      combineDone: "Combine complete.",
      combineBlocked: "The two files do not match. Nothing was changed.",
      working: "Working…",
      printing: "Building the Excel…",
      combining: "Combining…",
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
      tabPivots: "Pivots",
      tabAccounts: "Accounts",
      tabPayments: "Payment methods",
      secIncome: "Income",
      secExpense: "Expense",
      secPayments: "Payments",
      secPivots: "Pivots",
      navItems: "Items",
      navEntries: "Entries",
      editColumns: "Edit columns",
      addPage: "+ Page",
      addAccount: "+ Add account",
      addPayment: "+ Add method",
      qty: "Qty",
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
      monthly: "Monthly",
      yearly: "Yearly",
      daily: "Daily",
      periodMode: "Period",
      daysSection: "Days",
      monthsSection: "Months",
      entryViewDay: "Day",
      entryViewMonth: "Month",
      entryViewYear: "Year",
      addOnlyDaily: "Switch to Daily to add a row.",
      income: "Income",
      expenses: "Expenses",
      saved: "Saved",
      saving: "Saving…",
      notSaved: "Not saved",
      needNameNak: "Each started order needs date, pooja and payment.",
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
    },
    ml: {
      alreadyOpen: "മറ്റൊരിടത്ത് തുറന്നിരിക്കുന്നു",
      alreadyOpenBody: "അക്കൗണ്ട് മറ്റൊരു ടാബിൽ തുറന്നിരിക്കുന്നു. അത് അടച്ചശേഷം ഇവിടെ തുടരുക.",
      templeName: "Temple Accounts",
      accountsFy: "കണക്ക് 2026–27",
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
      tabPivots: "ചുരുക്കക്കണക്ക്",
      tabAccounts: "Accounts",
      tabPayments: "Payment methods",
      secIncome: "Income",
      secExpense: "Expense",
      secPayments: "Payments",
      secPivots: "Pivots",
      navItems: "Items",
      navEntries: "Entries",
      addPage: "+ Page",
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
      daily: "ദൈനംദിനം",
      periodMode: "കാലയളവ്",
      daysSection: "ദിവസങ്ങൾ",
      monthsSection: "മാസങ്ങൾ",
      entryViewDay: "ദിവസം",
      entryViewMonth: "മാസം",
      entryViewYear: "വർഷം",
      addOnlyDaily: "വരി ചേർക്കാൻ ദൈനംദിന കാഴ്ചയിലേക്ക് മാറുക.",
      income: "വരവ്",
      expenses: "ചെലവ്",
      saved: "സൂക്ഷിച്ചു",
      saving: "സൂക്ഷിക്കുന്നു…",
      notSaved: "സൂക്ഷിച്ചിട്ടില്ല",
      needNameNak: "ആരംഭിച്ച വഴിപാടിന് തീയതി, പൂജ, പേയ്മെന്റ് വേണം.",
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
  function vocab(id) {
    if (!id) return "";
    if (lang() !== "ml") return id;
    return FREQ_ML[id] || PAY_ML[id] || NAKSH_ML[id] || NAME_ML[id] || id;
  }
  function displayName(item) {
    if (!item) return "";
    if (lang() === "ml") return (item.nameMl || NAME_ML[item.name] || transliterateMl(item.name || "") || "").trim();
    const en = (item.name || "").trim();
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
    const v = (typed || "").trim();
    if (!v) return "";
    if (isMlText(v)) return transliterateEn(v);
    return v;
  }
  function personLabel(s, ml) {
    s = (s || "").trim();
    const fixed = (ml || "").trim();
    if (!s && !fixed) return "";
    if (lang() === "ml") {
      if (fixed) return fixed;
      if (isMlText(s)) return s;
      return transliterateMl(s);
    }
    if (isMlText(s)) return transliterateEn(s);
    return s;
  }
  function mlKeyFor(key) {
    if (!key || key === "templeName") return "";
    return key === "person" ? "personMl" : key + "Ml";
  }
  function commitPerson(row, key, typed) {
    if (!row) return;
    const mlKey = mlKeyFor(key);
    const old = (row[key] || "").trim();
    const oldMl = mlKey ? (row[mlKey] || "").trim() : "";
    const trimmed = (typed || "").trim();
    if (trimmed === personLabel(old, oldMl) && !isMlText(old)) return;
    if (mlKey && isMlText(trimmed)) {
      row[mlKey] = trimmed;
      row[key] = storePerson(trimmed);
      return;
    }
    const stored = storePerson(trimmed);
    row[key] = stored;
    if (mlKey && (!oldMl || oldMl === transliterateMl(old) || oldMl === old)) {
      row[mlKey] = stored ? transliterateMl(stored) : "";
    }
  }
  function nextSerial(list) {
    let n = 0;
    (list || []).forEach((r) => {
      const v = parseInt(r && r.id, 10);
      if (r && String(v) === String(r.id) && v > n) n = v;
    });
    return String(n + 1);
  }
  function takenPageKeys(ignoreId) {
    const used = new Set();
    ((state && state.pages) || []).forEach((p) => {
      if (ignoreId && p.id === ignoreId) return;
      if (p.id) used.add(String(p.id).toLowerCase());
      if (p.sheet) used.add(String(p.sheet).toLowerCase());
    });
    return used;
  }
  function uniquePageKey(name) {
    let base = String(name || "").replace(/[^A-Za-z0-9]+/g, "");
    if (!base || /^\d/.test(base)) base = "p" + base;
    base = base.charAt(0).toLowerCase() + base.slice(1);
    const used = takenPageKeys();
    let key = base || "page";
    let n = 2;
    while (used.has(key.toLowerCase())) {
      key = base + n;
      n += 1;
    }
    return key;
  }
  function uniqueSheet(name, pageId) {
    let base = String(name || "").replace(/\s+/g, "") || pageId || "Page";
    const used = takenPageKeys(pageId);
    let sheet = base;
    let n = 2;
    while (used.has(sheet.toLowerCase())) {
      sheet = base + n;
      n += 1;
    }
    return sheet;
  }
  function escAttr(s) {
    return String(s || "").replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;");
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
    return NAME_ML[v] || v;
  }
  function isStockMl(en, ml) {
    if (!ml || ml === en) return true;
    if (NAME_ML[en] === ml) return true;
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
    (state.orders || []).forEach((o) => {
      if (isMlText(o.name)) o.name = storePerson(o.name);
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
    if (lang() === "ml") {
      item.nameMl = v;
      const placeholders = ["New pooja", "New expense"];
      if (!(item.name || "").trim() || placeholders.indexOf(item.name) >= 0 || isMlText(item.name)) {
        item.name = EN_FROM_ML[v] || transliterateEn(v) || item.name || v;
      }
    } else {
      const stored = isMlText(v) ? (EN_FROM_ML[v] || transliterateEn(v) || v) : v;
      const old = item.name || "";
      item.name = stored;
      if (isStockMl(old, item.nameMl || "")) {
        item.nameMl = autoMl(stored);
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
  function orderStarted(o) {
    return !!(
      (o.date || "").trim() ||
      o.poojaId ||
      (o.paymentMode || "").trim() ||
      (o.name || "").trim() ||
      (o.nakshathra || "").trim() ||
      (o.refNumber || "").trim() ||
      Number(o.amount || 0)
    );
  }
  function orderComplete(o) {
    return !!(o.date && o.poojaId && o.paymentMode);
  }
  function orderVisible(o) {
    if (!orderComplete(o)) {
      if (!(o.date || "").trim()) return entryView.mode === "day";
      return entryDateMatches(o.date);
    }
    return entryDateMatches(o.date) && inPeriod(o.date);
  }
  function expenseVisible(e) {
    const complete = !!(e.date && e.itemId && e.paymentMode);
    if (!complete) {
      if (!(e.date || "").trim()) return entryView.mode === "day";
      return entryDateMatches(e.date);
    }
    return entryDateMatches(e.date) && inPeriod(e.date);
  }

  function accountsList() {
    return (state && state.accounts) || (meta && meta.accounts) || [
      { id: "cash", name: "Cash", locked: true },
      { id: "bank", name: "Bank", locked: true },
    ];
  }
  function paymentMethodsList() {
    return (state && state.paymentMethods) || (meta && meta.paymentMethods) || [];
  }
  function paymentOptions() {
    const methods = paymentMethodsList();
    if (methods.length) return methods.map((m) => ({ id: m.id, name: m.name || m.id }));
    return namesToOptions(meta.paymentModes || ["Cash", "Bank", "UPI", "Cheque"]);
  }
  function accountIdForPayment(ref) {
    const methods = paymentMethodsList();
    let m = methods.find((x) => x.id === ref) || methods.find((x) => x.name === ref);
    if (m && m.accountId) return m.accountId;
    return ref === "Cash" ? "cash" : "bank";
  }
  function isBankMode(mode) {
    return accountIdForPayment(mode) === "bank";
  }
  function openingIsSet(n) {
    return Number(n || 0) !== 0;
  }
  function periodOpeningMap() {
    const raw = (state && state.settings && state.settings.periodOpenings) || {};
    return raw && typeof raw === "object" ? raw : {};
  }
  function zeroBalances() {
    const bal = {};
    accountsList().forEach((a) => { bal[a.id] = 0; });
    return bal;
  }
  function entryPages() {
    return ((state && state.pages) || []).filter((p) => p.kind === "incomeEntries" || p.kind === "expenseEntries");
  }
  function pageById(id) {
    return ((state && state.pages) || []).find((p) => p.id === id) || null;
  }
  function pageRows(page) {
    const pid = typeof page === "string" ? page : page.id;
    if (pid === "poojas") return state.poojas || [];
    if (pid === "expenseItems") return state.expenseItems || [];
    if (pid === "donationTypes") return state.donationTypes || [];
    if (pid === "orders") return state.orders || [];
    if (pid === "donations") return state.donations || [];
    if (pid === "expenses") return state.expenses || [];
    if (!state.rows || typeof state.rows !== "object") state.rows = {};
    if (!state.rows[pid]) state.rows[pid] = [];
    return state.rows[pid];
  }
  function setPageRows(page, list) {
    const pid = typeof page === "string" ? page : page.id;
    if (pid === "poojas") state.poojas = list;
    else if (pid === "expenseItems") state.expenseItems = list;
    else if (pid === "donationTypes") state.donationTypes = list;
    else if (pid === "orders") state.orders = list;
    else if (pid === "donations") state.donations = list;
    else if (pid === "expenses") state.expenses = list;
    else {
      if (!state.rows || typeof state.rows !== "object") state.rows = {};
      state.rows[pid] = list;
    }
  }
  function itemKeyForPage(page) {
    const col = (page.columns || []).find((c) => c.role === "item");
    if (col) return col.key;
    if (page.id === "orders") return "poojaId";
    if (page.id === "donations") return "typeId";
    return "itemId";
  }
  function personKeyForPage(page) {
    const col = (page.columns || []).find((c) => c.role === "person");
    if (col) return col.key;
    return page.id === "expenses" ? "person" : "name";
  }
  function findItem(pageId, itemId) {
    return pageRows(pageId).find((it) => it.id === itemId) || null;
  }
  function entryQuantity(amount, price) {
    const p = Number(price || 0);
    const a = Number(amount || 0);
    if (!p) return "";
    const q = a / p;
    return Math.abs(q - Math.round(q)) < 1e-9 ? Math.round(q) : Math.round(q * 1e6) / 1e6;
  }
  function itemPriceForRow(page, row) {
    const item = findItem(page.sourcePageId || "", row[itemKeyForPage(page)]);
    return item ? Number(item.price || 0) : 0;
  }
  function hasQuantity(row) {
    return row.quantity !== "" && row.quantity != null && !Number.isNaN(Number(row.quantity));
  }
  /** Fill quantity from amount÷price only when quantity is missing (e.g. import). */
  function ensureQuantity(page, row) {
    if (hasQuantity(row)) return;
    const q = entryQuantity(row.amount, itemPriceForRow(page, row));
    if (q !== "") row.quantity = q;
  }
  function applyQuantityToAmount(page, row) {
    const p = itemPriceForRow(page, row);
    if (!p || !hasQuantity(row)) return;
    row.amount = Math.round(Number(row.quantity) * p * 100) / 100;
  }
  function syncEntryFromItem(page, row) {
    if (!hasQuantity(row)) row.quantity = 1;
    applyQuantityToAmount(page, row);
  }
  function commitCustomField(page, row, col, raw) {
    const text = raw == null ? "" : String(raw);
    if (col.role === "person") {
      commitPerson(row, col.key, text.trim());
      return;
    }
    if (col.role === "name" || col.key === "name") {
      writeMasterName(row, text);
      return;
    }
    if (col.role === "quantity" || col.key === "quantity") {
      row.quantity = text === "" ? "" : Number(text);
      if (isEntryKind(page.kind)) applyQuantityToAmount(page, row);
      return;
    }
    if (col.role === "price" || col.key === "price" || col.role === "amount" || col.key === "amount") {
      row[col.key] = Number(text || 0);
      if ((col.role === "amount" || col.key === "amount") && isEntryKind(page.kind)) ensureQuantity(page, row);
      if ((col.role === "price" || col.key === "price") && (page.kind === "incomeItems" || page.kind === "expenseItems")) {
        applyItemPrice(page, row);
      }
      return;
    }
    if (col.role === "date" || col.key === "date") {
      row[col.key] = text;
      if (isEntryKind(page.kind)) expandRangeToIncludeDate(row.date);
      return;
    }
    row[col.key] = text;
  }
  function applyItemPrice(itemPage, item) {
    const price = Number(item.price || 0);
    (state.pages || []).forEach((entry) => {
      if (entry.sourcePageId !== itemPage.id || !isEntryKind(entry.kind)) return;
      const key = itemKeyForPage(entry);
      pageRows(entry).forEach((er) => {
        if (er[key] !== item.id || er.amountOverridden) return;
        const q = hasQuantity(er) ? Number(er.quantity) : 1;
        er.amount = Math.round(q * price * 100) / 100;
      });
    });
  }
  function recomputeQuantity(page, row) {
    ensureQuantity(page, row);
  }
  function ordersPage() {
    return pageById("orders") || { kind: "incomeEntries", sourcePageId: "poojas", columns: [{ role: "item", key: "poojaId" }] };
  }
  function expensesPage() {
    return pageById("expenses") || { kind: "expenseEntries", sourcePageId: "expenseItems", columns: [{ role: "item", key: "itemId" }] };
  }
  function applyFlowBalances(bal, dFrom, dTo) {
    if (!dFrom || !dTo || dFrom >= dTo) return bal;
    const out = { ...bal };
    entryPages().forEach((page) => {
      const income = page.kind === "incomeEntries";
      pageRows(page).forEach((row) => {
        const d = (row.date || "").slice(0, 10);
        if (d.length < 10 || d < dFrom || d >= dTo) return;
        const amt = Number(row.amount || 0);
        const acc = accountIdForPayment(row.paymentMode || "Cash");
        out[acc] = Number(out[acc] || 0) + (income ? amt : -amt);
      });
    });
    return out;
  }
  function openingBalancesAt(asOf) {
    const bal = zeroBalances();
    bal.cash = Number((state && state.settings && state.settings.openingCash) || 0);
    bal.bank = Number((state && state.settings && state.settings.openingBank) || 0);
    const start = booksStart();
    const as = (asOf || "").slice(0, 10);
    if (as.length < 10) return bal;
    const po = periodOpeningMap();
    const keys = Object.keys(po)
      .map((d) => (d || "").slice(0, 10))
      .filter((d) => d.length === 10 && d >= start && d <= as)
      .sort();
    let cursor = start;
    let cur = { ...bal };
    keys.forEach((k) => {
      cur = applyFlowBalances(cur, cursor, k);
      const ov = po[k] || {};
      accountsList().forEach((a) => {
        if (openingIsSet(ov[a.id])) cur[a.id] = Number(ov[a.id]);
      });
      if (openingIsSet(ov.cash)) cur.cash = Number(ov.cash);
      if (openingIsSet(ov.bank)) cur.bank = Number(ov.bank);
      cursor = k;
    });
    return applyFlowBalances(cur, cursor, as);
  }
  function openingAt(asOf) {
    const bal = openingBalancesAt(asOf);
    return { cash: Number(bal.cash || 0), bank: Number(bal.bank || 0), balances: bal };
  }
  function applyFlow(cash, bank, dFrom, dTo) {
    const bal = applyFlowBalances({ cash, bank }, dFrom, dTo);
    return { cash: Number(bal.cash || 0), bank: Number(bal.bank || 0) };
  }
  function storedPeriodOpening(df) {
    const ov = periodOpeningMap()[df] || {};
    const out = {};
    accountsList().forEach((a) => { out[a.id] = Number(ov[a.id] || 0); });
    out.cash = Number(ov.cash != null ? ov.cash : out.cash || 0);
    out.bank = Number(ov.bank != null ? ov.bank : out.bank || 0);
    return out;
  }
  function accountEditable(accountId) {
    const df = periodFrom();
    const ov = storedPeriodOpening(df);
    if (openingIsSet(ov[accountId])) return false;
    if (df === booksStart()) {
      if (accountId === "cash" && openingIsSet(state.settings.openingCash)) return false;
      if (accountId === "bank" && openingIsSet(state.settings.openingBank)) return false;
    }
    return true;
  }
  function cashEditable() { return accountEditable("cash"); }
  function bankEditable() { return accountEditable("bank"); }
  function setPeriodOpeningField(field, value) {
    const df = periodFrom();
    if (!df) return;
    if (!state.settings.periodOpenings || typeof state.settings.periodOpenings !== "object") {
      state.settings.periodOpenings = {};
    }
    const cur = state.settings.periodOpenings[df] || {};
    cur[field] = Number(value || 0);
    state.settings.periodOpenings[df] = cur;
    if (df === booksStart()) {
      if (field === "cash") state.settings.openingCash = cur.cash;
      if (field === "bank") state.settings.openingBank = cur.bank;
    }
  }
  function pivotBlock(dFrom, dTo) {
    const opening = openingBalancesAt(dFrom);
    const flows = {};
    accountsList().forEach((a) => { flows[a.id] = { in: 0, out: 0 }; });
    const incomePages = [];
    const expensePages = [];
    let income = 0;
    let expense = 0;
    entryPages().forEach((page) => {
      const ikey = itemKeyForPage(page);
      const source = {};
      pageRows(page.sourcePageId || "").forEach((it) => { source[it.id] = it; });
      const byItem = {};
      let pageAmt = 0;
      let pageCnt = 0;
      const isIncome = page.kind === "incomeEntries";
      pageRows(page).forEach((row) => {
        const d = (row.date || "").slice(0, 10);
        if (d.length < 10 || d < dFrom || d > dTo) return;
        const amt = Number(row.amount || 0);
        const iid = row[ikey] || "";
        const item = source[iid] || {};
        const slot = byItem[iid || "_"] || { itemId: iid, name: displayName(item) || iid || "—", count: 0, amount: 0 };
        slot.count += 1;
        slot.amount += amt;
        byItem[iid || "_"] = slot;
        pageAmt += amt;
        pageCnt += 1;
        const acc = accountIdForPayment(row.paymentMode || "Cash");
        if (!flows[acc]) flows[acc] = { in: 0, out: 0 };
        if (isIncome) flows[acc].in += amt;
        else flows[acc].out += amt;
      });
      const shown = Object.values(byItem).filter((x) => Math.round(x.amount * 100) !== 0); // never list a 0-value item
      if (shown.length) {
        const group = {
          pageId: page.id,
          name: page.name || page.id,
          count: pageCnt,
          amount: pageAmt,
          items: shown.sort((a, b) => String(a.name).localeCompare(String(b.name))),
        };
        if (isIncome) { incomePages.push(group); income += pageAmt; }
        else { expensePages.push(group); expense += pageAmt; }
      }
    });
    const closing = { ...opening };
    Object.keys(flows).forEach((aid) => {
      closing[aid] = Number(closing[aid] || 0) + flows[aid].in - flows[aid].out;
    });
    return {
      opening, closing, flows, incomePages, expensePages, income, expense,
      openingTotal: Object.values(opening).reduce((s, n) => s + Number(n || 0), 0),
      closingTotal: Object.values(closing).reduce((s, n) => s + Number(n || 0), 0),
    };
  }
  function datesWithRows(dFrom, dTo) {
    const keys = new Set();
    const consider = (raw) => {
      const d = (raw || "").slice(0, 10);
      if (d.length < 10) return;
      if (dFrom && d < dFrom) return;
      if (dTo && d > dTo) return;
      keys.add(d);
    };
    entryPages().forEach((page) => {
      pageRows(page).forEach((row) => {
        if (row.draft) return;
        consider(row.date);
      });
    });
    (state.orders || []).forEach((row) => { if (!row.draft) consider(row.date); });
    (state.donations || []).forEach((row) => { if (!row.draft) consider(row.date); });
    (state.expenses || []).forEach((row) => { if (!row.draft) consider(row.date); });
    return [...keys].sort();
  }

  function defaultViewDate() {
    const today = new Date().toISOString().slice(0, 10);
    const df = periodFrom();
    const dt = periodTo();
    if (df && today < df) return df;
    if (dt && today > dt) return dt;
    return today;
  }
  function ensureEntryView() {
    if (!entryView.day) entryView.day = defaultViewDate();
    if (!entryView.month) entryView.month = entryView.day.slice(0, 7);
    if (!entryView.year) entryView.year = entryView.day.slice(0, 4);
  }
  function entryAddDate() {
    ensureEntryView();
    return entryView.day || defaultViewDate();
  }
  function canAddEntryRow() {
    return entryView.mode === "day";
  }
  function entryDateMatches(dateStr) {
    ensureEntryView();
    const d = (dateStr || "").slice(0, 10);
    if (entryView.mode === "day") {
      if (!d) return true;
      return d === entryView.day;
    }
    if (!d) return false;
    if (entryView.mode === "month") return d.slice(0, 7) === entryView.month;
    if (entryView.mode === "year") return d.slice(0, 4) === entryView.year;
    return true;
  }
  function syncEntryAddButtons() {
    const allow = canAddEntryRow();
    ["add-order", "add-expense"].forEach((id) => {
      const btn = $(id);
      if (!btn) return;
      btn.disabled = !allow;
      btn.title = allow ? "" : t("addOnlyDaily");
      btn.classList.toggle("hidden", false);
    });
    document.querySelectorAll("[data-add-entry]").forEach((btn) => {
      btn.disabled = !allow;
      btn.title = allow ? "" : t("addOnlyDaily");
    });
  }
  function refreshEntryViews() {
    syncEntryAddButtons();
    renderOrders();
    renderExpenses();
    // The Day / Month / Year control sits inside the page. A normal redraw keeps
    // the focused page as-is, so Donations (and any custom entry page) stayed
    // empty after switching to Yearly until another tab forced a rebuild.
    renderCustomPages({ rebuildFocused: true });
  }
  function mountEntryViewBar(host) {
    if (!host) return;
    ensureEntryView();
    host.innerHTML = "";
    host.classList.remove("hidden");
    const modes = document.createElement("div");
    modes.className = "entry-view-switch";
    [["day", "daily"], ["month", "monthly"], ["year", "yearly"]].forEach(([mode, labelKey]) => {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "btn" + (entryView.mode === mode ? " primary" : "");
      btn.textContent = t(labelKey);
      btn.addEventListener("click", () => {
        entryView.mode = mode;
        refreshEntryViews();
        mountAllEntryViewBars();
      });
      modes.appendChild(btn);
    });
    const pick = document.createElement("label");
    pick.className = "entry-view-pick";
    const span = document.createElement("span");
    const input = document.createElement("input");
    if (entryView.mode === "day") {
      span.textContent = t("entryViewDay");
      input.type = "date";
      input.value = entryView.day;
      input.addEventListener("change", () => {
        entryView.day = (input.value || "").slice(0, 10) || defaultViewDate();
        entryView.month = entryView.day.slice(0, 7);
        entryView.year = entryView.day.slice(0, 4);
        expandRangeToIncludeDate(entryView.day);
        refreshEntryViews();
      });
    } else if (entryView.mode === "month") {
      span.textContent = t("entryViewMonth");
      input.type = "month";
      input.value = entryView.month;
      input.addEventListener("change", () => {
        entryView.month = (input.value || "").slice(0, 7) || defaultViewDate().slice(0, 7);
        entryView.day = entryView.month + "-01";
        entryView.year = entryView.month.slice(0, 4);
        refreshEntryViews();
      });
    } else {
      span.textContent = t("entryViewYear");
      input.type = "number";
      input.min = "2000";
      input.max = "2100";
      input.value = entryView.year;
      input.addEventListener("change", () => {
        entryView.year = String(input.value || defaultViewDate().slice(0, 4)).slice(0, 4);
        entryView.month = entryView.year + "-01";
        entryView.day = entryView.year + "-01-01";
        refreshEntryViews();
      });
    }
    pick.append(span, input);
    host.append(modes, pick);
  }
  function mountAllEntryViewBars() {
    mountEntryViewBar($("orders-view-bar"));
    mountEntryViewBar($("expenses-view-bar"));
    document.querySelectorAll("[data-entry-view-bar]").forEach((el) => mountEntryViewBar(el));
    syncEntryAddButtons();
  }
  function formatIso(iso) {
    const names = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
    const parts = (iso || "").split("-");
    if (parts.length < 3) return iso || "";
    return `${Number(parts[2])} ${names[Number(parts[1]) - 1]} ${parts[0]}`;
  }

  function paintOpening() {
    if (!state) return;
    const host = $("opening-accounts");
    if (!host) return;
    const df = periodFrom();
    const ov = storedPeriodOpening(df);
    const books = booksStart();
    host.innerHTML = "";
    accountsList().forEach((acc) => {
      const label = document.createElement("label");
      const span = document.createElement("span");
      span.textContent = "Opening " + (acc.name || acc.id);
      const input = document.createElement("input");
      input.type = "number";
      input.step = "0.01";
      input.dataset.accountId = acc.id;
      let val = Number(ov[acc.id] || 0);
      if (!openingIsSet(val) && df === books) {
        if (acc.id === "cash") val = Number(state.settings.openingCash || 0);
        if (acc.id === "bank") val = Number(state.settings.openingBank || 0);
      }
      input.value = val;
      input.readOnly = !accountEditable(acc.id);
      input.addEventListener("change", () => {
        if (!accountEditable(acc.id)) { paintOpening(); return; }
        setPeriodOpeningField(acc.id, input.value);
        scheduleSave();
        paintOpening();
        renderPivots();
      });
      label.appendChild(span);
      label.appendChild(input);
      host.appendChild(label);
    });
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
      const guard = comboGuard;
      setTimeout(() => {
        if (comboGuard !== guard) {
          comboPicking = false;
          comboChosen = false;
          return;
        }
        comboPicking = false;
        comboChosen = false;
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
        incoming.donationTypes = mergeById(state.donationTypes, incoming.donationTypes);
        incoming.orders = mergeById(state.orders, incoming.orders);
        incoming.donations = mergeById(state.donations, incoming.donations);
        incoming.expenses = mergeById(state.expenses, incoming.expenses);
        if (incoming.rows && typeof incoming.rows === "object") {
          const prevRows = state.rows && typeof state.rows === "object" ? state.rows : {};
          const mergedRows = {};
          Object.keys(incoming.rows).forEach((pid) => {
            mergedRows[pid] = mergeById(prevRows[pid], incoming.rows[pid]);
          });
          incoming.rows = mergedRows;
        }
        if (state.settings && incoming.settings) {
          Object.assign(state.settings, incoming.settings);
          incoming.settings = state.settings;
        }
      }
      state = incoming;
    }
    if (data.meta) meta = data.meta;
    if (data.pivots) pivots = data.pivots;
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

  function syncHeaderDates() {
    const fromEl = $("set-from");
    const toEl = $("set-to");
    if (fromEl) fromEl.value = (state.settings.dateFrom || "").slice(0, 10);
    if (toEl) toEl.value = (state.settings.dateTo || "").slice(0, 10);
    const df = periodFrom();
    const dt = periodTo();
    if ($("fy-line")) $("fy-line").textContent = df && dt ? `${formatIso(df)} – ${formatIso(dt)}` : "";
  }

  function expandRangeToIncludeDate(raw) {
    if (!state || !state.settings) return false;
    const d = (raw || "").slice(0, 10);
    if (d.length < 10) return false;
    let changed = false;
    const curFrom = (state.settings.dateFrom || "").slice(0, 10);
    const curTo = (state.settings.dateTo || "").slice(0, 10);
    if (!curFrom || d < curFrom) {
      state.settings.dateFrom = d;
      changed = true;
    }
    if (!curTo || d > curTo) {
      state.settings.dateTo = d;
      changed = true;
    }
    if (changed) syncHeaderDates();
    return changed;
  }

  function applyServerEcho(data) {
    if (!state || !data) return;
    const ids = data.ids || {};
    const receipts = data.receipts || {};
    const refKeys = ["poojaId", "itemId", "typeId"];
    function remapRow(row) {
      if (!row) return;
      if (ids[row.id]) row.id = String(ids[row.id]);
      refKeys.forEach((key) => {
        if (ids[row[key]]) row[key] = String(ids[row[key]]);
      });
      if (receipts[row.id] && !row.receiptNo) row.receiptNo = receipts[row.id];
    }
    ["poojas", "expenseItems", "donationTypes", "orders", "donations", "expenses"].forEach((key) => {
      (state[key] || []).forEach(remapRow);
    });
    Object.keys(state.rows || {}).forEach((pid) => {
      (state.rows[pid] || []).forEach(remapRow);
    });
    const remoteNext = data.settings && Number(data.settings.nextReceipt || 0);
    if (remoteNext && state.settings && remoteNext > Number(state.settings.nextReceipt || 0)) {
      state.settings.nextReceipt = remoteNext;
    }
  }

  function queueSave() {
    dirty = true;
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

  function scheduleSave() {
    editSeq += 1;
    queueSave();
  }

  let saveWait = null;
  // A save already on its way is waited for (never skipped), so Export / Print / Quit cannot run on a half-saved book.
  async function saveNow() {
    let waited = false;
    while (saveWait) { waited = true; await saveWait; }
    if (waited && !dirty) return true;
    const run = saveOnce();
    saveWait = run.finally(() => { saveWait = null; });
    return run;
  }

  async function saveOnce() {
    if (!state || blocked) return false;
    if (saveFlight) return false;
    const err = orderSaveError();
    paintOrderRows();
    if (err) {
      showBanner(err, true);
      setSaveChip("");
      return false;
    }
    const seq = editSeq;
    const body = JSON.stringify({ state });
    saveFlight = seq;
    let failed = false;
    try {
      const data = await api("/api/state", {
        method: "PUT",
        headers: { "Content-Type": "application/json" },
        body,
      });
      if (seq !== editSeq) {
        applyServerEcho(data);
        dirty = true;
        setSaveChip("saving");
        return false;
      }
      applyServerEcho(data); // give the live rows their real ids first, so Delete/edit on a just-added row still finds it
      applyPayload(data);
      if (seq === editSeq) dirty = false;
      if (!meta.excelError) showBanner("");
      setSaveChip("saved");
      paintOpening();
      const payBody = $("payment-body");
      if (payBody && !(document.activeElement && payBody.contains(document.activeElement))) renderPayments();
      if (activeSection === "pivots") { // pivots are rebuilt when their tab opens; skip the heavy work otherwise
        renderMonthPivot();
        renderYearPivot();
        renderPeriodPivot();
      }
      renderCustomPages();
      return true;
    } catch (err) {
      failed = true;
      showBanner(err.message, true);
      setSaveChip("");
      paintOrderRows();
      return false;
    } finally {
      saveFlight = 0;
      if (dirty) {
        clearTimeout(saveTimer);
        // A refused save is retried slowly (the whole book is re-sent); the next edit saves at once.
        saveTimer = setTimeout(saveNow, failed ? 5000 : 400);
      }
    }
  }

  function poojaById(id) {
    return (state.poojas || []).find((p) => p.id === id);
  }
  function itemById(id) {
    return (state.expenseItems || []).find((e) => e.id === id);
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
  function liveExpense(id) {
    return (state.expenses || []).find((x) => x.id === id);
  }

  function renderPoojas() {
    const head = $("pooja-head");
    if (head) {
      const extras = ((pageById("poojas") || {}).columns || []).filter((c) => !c.locked).map((c) => c.label || c.key);
      head.innerHTML = `<tr>
        <th data-i18n="colName">Name</th><th data-i18n="colFrequency">Frequency</th><th data-i18n="colPrice">Price</th>
        <th data-i18n="colVariable">Variable</th><th data-i18n="colDuplicates">Duplicates allowed</th>
        ${extras.map((x) => `<th>${x}</th>`).join("")}<th></th></tr>`;
    }
    hideCombo();
    const body = $("pooja-body");
    body.innerHTML = "";
    (state.poojas || []).forEach((p) => {
      const tr = document.createElement("tr");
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
      price.addEventListener("input", () => {
        const row = livePooja(p.id);
        if (!row) return;
        row.price = Number(price.value || 0);
        scheduleSave();
      });
      price.addEventListener("change", () => {
        const row = livePooja(p.id);
        if (!row) return;
        row.price = Number(price.value || 0);
        (state.orders || []).forEach((o) => {
          if (o.poojaId !== row.id) return;
          const q = hasQuantity(o) ? Number(o.quantity) : 1;
          o.amount = Math.round(q * row.price * 100) / 100;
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
    const head = $("item-head");
    if (head) {
      const extras = ((pageById("expenseItems") || {}).columns || []).filter((c) => !c.locked).map((c) => c.label || c.key);
      head.innerHTML = `<tr>
        <th data-i18n="colName">Name</th><th data-i18n="colPrice">Price</th><th data-i18n="colVariable">Variable</th>
        ${extras.map((x) => `<th>${x}</th>`).join("")}<th></th></tr>`;
    }
    const body = $("item-body");
    body.innerHTML = "";
    (state.expenseItems || []).forEach((it) => {
      const tr = document.createElement("tr");
      const name = document.createElement("input");
      name.value = displayName(it);
      const commitItemName = (rerender) => {
        const row = liveItem(it.id);
        if (!row) return;
        writeMasterName(row, name.value);
        scheduleSave();
        if (rerender) {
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
      price.addEventListener("input", () => {
        const row = liveItem(it.id);
        if (!row) return;
        row.price = Number(price.value || 0);
        scheduleSave();
      });
      price.addEventListener("change", () => {
        const row = liveItem(it.id);
        if (!row) return;
        row.price = Number(price.value || 0);
        (state.expenses || []).forEach((e) => {
          if (e.itemId !== row.id || e.amountOverridden) return;
          const q = hasQuantity(e) ? Number(e.quantity) : 1;
          e.amount = Math.round(q * row.price * 100) / 100;
        });
        scheduleSave();
        renderExpenses();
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

  function datesOverlap(a1, a2, b1, b2) {
    if (!a1 || !a2 || !b1 || !b2) return false;
    return a1 <= b2 && b1 <= a2;
  }

  function findOrderClash(order) {
    const pooja = poojaById(order.poojaId);
    if (!pooja || pooja.frequency === "one" || pooja.duplicatesAllowed !== false) return null;
    const [s, e] = periodBounds(order, pooja);
    return (state.orders || []).find((other) => {
      if (other.id === order.id || other.poojaId !== order.poojaId) return false;
      const [os, oe] = periodBounds(other, pooja);
      return datesOverlap(s, e, os, oe);
    }) || null;
  }

  function orderSaveError() {
    if (!state) return "";
    for (const o of state.orders || []) {
      if (orderStarted(o) && !orderComplete(o)) return t("needNameNak");
    }
    for (const o of state.orders || []) {
      if (findOrderClash(o)) return t("periodClash");
    }
    return "";
  }

  function paintOrderRows() {
    const bad = {};
    (state.orders || []).forEach((o) => {
      if ((orderStarted(o) && !orderComplete(o)) || findOrderClash(o)) bad[o.id] = true;
    });
    document.querySelectorAll("#order-body tr").forEach((tr) => {
      tr.classList.toggle("row-bad", !!bad[tr.dataset.id]);
    });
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

  function renderOrders() {
    hideCombo();
    const head = $("order-head");
    if (head) {
      const extras = ((pageById("orders") || {}).columns || []).filter((c) => !c.locked).map((c) => c.label || c.key);
      head.innerHTML = `<tr>
        <th>Sl</th><th data-i18n="colDate">Date</th><th data-i18n="colPooja">Pooja</th><th data-i18n="colPeriod">Period</th>
        <th data-i18n="qty">Qty</th><th data-i18n="colAmount">Amount</th><th data-i18n="colName">Name</th>
        <th data-i18n="colNakshathra">Nakshathra</th><th data-i18n="colPayment">Payment</th>
        <th data-i18n="colRef">Ref (optional)</th>${extras.map((x) => `<th>${x}</th>`).join("")}<th></th></tr>`;
    }
    const body = $("order-body");
    body.innerHTML = "";
    const opts = (state.poojas || []).map(itemOption);
    let orderSl = 0;
    (state.orders || []).forEach((o) => {
      if (!orderVisible(o)) return;
      orderSl += 1;
      const tr = document.createElement("tr");
      tr.dataset.id = o.id;
      const date = document.createElement("input");
      date.type = "date";
      date.value = o.date || "";
      date.addEventListener("change", () => {
        const row = liveOrder(o.id);
        if (!row) return;
        row.date = date.value;
        expandRangeToIncludeDate(row.date);
        if (!row.periodStart) {
          row.periodStart = date.value;
          row.periodEnd = date.value;
        }
        scheduleSave();
        if (!orderVisible(row)) renderOrders();
      });
      const pooja = poojaById(o.poojaId);
      const opage = ordersPage();
      ensureQuantity(opage, o);
      const poojaCombo = combo(opts, o.poojaId, (id) => {
        const row = liveOrder(o.id);
        if (!row) return;
        const prev = poojaById(row.poojaId);
        row.poojaId = id;
        const p = poojaById(id);
        syncEntryFromItem(opage, row);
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
            qty.value = cur.quantity === "" || cur.quantity == null ? "" : cur.quantity;
            amount.value = cur.amount || "";
          }
        });
      });
      const qty = document.createElement("input");
      qty.type = "number";
      qty.min = "0";
      qty.step = "any";
      qty.value = o.quantity === "" || o.quantity == null ? "" : o.quantity;
      qty.addEventListener("change", () => {
        const row = liveOrder(o.id);
        if (!row) return;
        row.quantity = qty.value === "" ? "" : Number(qty.value);
        applyQuantityToAmount(opage, row);
        amount.value = row.amount || "";
        scheduleSave();
      });
      const amount = document.createElement("input");
      amount.type = "number";
      amount.min = "0";
      amount.step = "0.01";
      amount.value = o.amount || "";
      amount.title = displayName(pooja) || "";
      amount.addEventListener("change", () => {
        const row = liveOrder(o.id);
        if (!row) return;
        row.amount = Number(amount.value || 0);
        ensureQuantity(opage, row);
        qty.value = row.quantity === "" || row.quantity == null ? "" : row.quantity;
        scheduleSave();
      });
      const name = document.createElement("input");
      name.value = personLabel(o.name || "", o.nameMl);
      name.addEventListener("input", () => {
        const row = liveOrder(o.id);
        if (!row) return;
        commitPerson(row, "name", name.value.trim());
        scheduleSave();
      });
      name.addEventListener("change", () => {
        const row = liveOrder(o.id);
        if (!row) return;
        commitPerson(row, "name", name.value.trim());
        scheduleSave();
      });
      const nak = combo(namesToOptions(meta.nakshathras || []), o.nakshathra, (id) => {
        const row = liveOrder(o.id);
        if (!row) return;
        row.nakshathra = id;
        scheduleSave();
      }, { allowEmpty: true, emptyLabel: "" });
      const pay = combo(paymentOptions(), o.paymentMode || "Cash", (id) => {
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
      const td = (n) => {
        const c = document.createElement("td");
        c.appendChild(n);
        return c;
      };
      const extraCells = [];
      ((pageById("orders") || {}).columns || []).filter((c) => !c.locked).forEach((c) => {
        const inp = document.createElement("input");
        inp.value = o[c.key] || "";
        inp.addEventListener("input", () => {
          const row = liveOrder(o.id);
          if (!row) return;
          row[c.key] = inp.value;
          scheduleSave();
        });
        extraCells.push(td(inp));
      });
      const slCell = document.createElement("td");
      slCell.textContent = String(orderSl);
      tr.append(
        slCell,
        td(date),
        td(poojaCombo),
        td(periodCell(o, pooja)),
        td(qty),
        td(amount),
        td(name),
        td(nak),
        td(pay),
        td(ref),
        ...extraCells,
        td(del)
      );
      body.appendChild(tr);
    });
    paintOrderRows();
  }

  function renderExpenses() {
    hideCombo();
    const head = $("expense-head");
    if (head) {
      const extras = ((pageById("expenses") || {}).columns || []).filter((c) => !c.locked).map((c) => c.label || c.key);
      head.innerHTML = `<tr>
        <th>Sl</th><th data-i18n="colDate">Date</th><th data-i18n="colExpense">Expense</th><th data-i18n="qty">Qty</th>
        <th data-i18n="colAmount">Amount</th><th data-i18n="colPerson">Person</th><th data-i18n="colRemarks">Remarks</th>
        <th data-i18n="colPayment">Payment</th>${extras.map((x) => `<th>${x}</th>`).join("")}<th></th></tr>`;
    }
    const body = $("expense-body");
    body.innerHTML = "";
    const opts = (state.expenseItems || []).map(itemOption);
    let expenseSl = 0;
    (state.expenses || []).forEach((e) => {
      if (!expenseVisible(e)) return;
      expenseSl += 1;
      const tr = document.createElement("tr");
      const date = document.createElement("input");
      date.type = "date";
      date.value = e.date || "";
      date.addEventListener("change", () => {
        const row = liveExpense(e.id);
        if (!row) return;
        row.date = date.value;
        expandRangeToIncludeDate(row.date);
        scheduleSave();
        if (!expenseVisible(row)) renderExpenses();
      });
      const epage = expensesPage();
      ensureQuantity(epage, e);
      const comboEl = combo(opts, e.itemId, (id) => {
        const row = liveExpense(e.id);
        if (!row) return;
        row.itemId = id;
        syncEntryFromItem(epage, row);
        scheduleSave();
        later(() => {
          const cur = liveExpense(e.id) || row;
          qty.value = cur.quantity === "" || cur.quantity == null ? "" : cur.quantity;
          amount.value = cur.amount || "";
        });
      });
      const qty = document.createElement("input");
      qty.type = "number";
      qty.min = "0";
      qty.step = "any";
      qty.value = e.quantity === "" || e.quantity == null ? "" : e.quantity;
      qty.addEventListener("change", () => {
        const row = liveExpense(e.id);
        if (!row) return;
        row.quantity = qty.value === "" ? "" : Number(qty.value);
        applyQuantityToAmount(epage, row);
        amount.value = row.amount || "";
        scheduleSave();
      });
      const amount = document.createElement("input");
      amount.type = "number";
      amount.min = "0";
      amount.step = "0.01";
      amount.value = e.amount || "";
      amount.addEventListener("change", () => {
        const row = liveExpense(e.id);
        if (!row) return;
        row.amount = Number(amount.value || 0);
        ensureQuantity(epage, row);
        qty.value = row.quantity === "" || row.quantity == null ? "" : row.quantity;
        scheduleSave();
      });
      const person = document.createElement("input");
      person.value = personLabel(e.person || "", e.personMl);
      person.addEventListener("input", () => {
        const row = liveExpense(e.id);
        if (!row) return;
        commitPerson(row, "person", person.value.trim());
        scheduleSave();
      });
      person.addEventListener("change", () => {
        const row = liveExpense(e.id);
        if (!row) return;
        commitPerson(row, "person", person.value.trim());
        scheduleSave();
      });
      const remarks = document.createElement("input");
      remarks.value = e.remarks || "";
      remarks.addEventListener("input", () => {
        const row = liveExpense(e.id);
        if (!row) return;
        row.remarks = remarks.value.trim();
        scheduleSave();
      });
      remarks.addEventListener("change", () => {
        const row = liveExpense(e.id);
        if (!row) return;
        row.remarks = remarks.value.trim();
        scheduleSave();
      });
      const pay = combo(paymentOptions(), e.paymentMode || "Cash", (id) => {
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
      const extraCells = [];
      ((pageById("expenses") || {}).columns || []).filter((c) => !c.locked).forEach((c) => {
        const inp = document.createElement("input");
        inp.value = e[c.key] || "";
        inp.addEventListener("input", () => {
          const row = liveExpense(e.id);
          if (!row) return;
          row[c.key] = inp.value;
          scheduleSave();
        });
        extraCells.push(td(inp));
      });
      const slCell = document.createElement("td");
      slCell.textContent = String(expenseSl);
      tr.append(slCell, td(date), td(comboEl), td(qty), td(amount), td(person), td(remarks), td(pay), ...extraCells, td(del));
      body.appendChild(tr);
    });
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


  function ensurePivotPeriodRange() {
    if (!filters.periodFrom) filters.periodFrom = periodFrom() || defaultViewDate();
    if (!filters.periodTo) filters.periodTo = periodTo() || filters.periodFrom || defaultViewDate();
    if (filters.periodFrom && filters.periodTo && filters.periodTo < filters.periodFrom) {
      filters.periodTo = filters.periodFrom;
    }
    const fromEl = $("pivot-period-from");
    const toEl = $("pivot-period-to");
    if (fromEl && fromEl.value !== filters.periodFrom) fromEl.value = filters.periodFrom || "";
    if (toEl && toEl.value !== filters.periodTo) toEl.value = filters.periodTo || "";
  }

  function setPivotMode(mode) {
    filters.pivotMode = ["yearly", "monthly", "daily", "period"].includes(mode) ? mode : "monthly";
    const yearlyBtn = $("pivot-yearly");
    const monthlyBtn = $("pivot-monthly");
    const dailyBtn = $("pivot-daily");
    const periodBtn = $("pivot-period");
    if (yearlyBtn) yearlyBtn.classList.toggle("primary", filters.pivotMode === "yearly");
    if (monthlyBtn) monthlyBtn.classList.toggle("primary", filters.pivotMode === "monthly");
    if (dailyBtn) dailyBtn.classList.toggle("primary", filters.pivotMode === "daily");
    if (periodBtn) periodBtn.classList.toggle("primary", filters.pivotMode === "period");
    const yearView = $("pivot-year-view");
    const monthView = $("pivot-month-view");
    const dayView = $("pivot-day-view");
    const periodView = $("pivot-period-view");
    if (yearView) yearView.classList.toggle("hidden", filters.pivotMode !== "yearly");
    if (monthView) monthView.classList.toggle("hidden", filters.pivotMode !== "monthly");
    if (dayView) dayView.classList.toggle("hidden", filters.pivotMode !== "daily");
    if (periodView) periodView.classList.toggle("hidden", filters.pivotMode !== "period");
    if (filters.pivotMode === "period") ensurePivotPeriodRange();
    if (filters.pivotMode === "daily") {
      if (!filters.day) filters.day = defaultViewDate();
      const dayEl = $("flt-day");
      if (dayEl && dayEl.value !== filters.day) dayEl.value = filters.day;
    }
  }

  function renderPivots() {
    if (!state) return;
    hideCombo();
    setPivotMode(filters.pivotMode || "monthly");
    const months = viewMonths().map((m) => ({ id: m, name: monthLabel(m) }));
    const periodLabel = $("fy-line").textContent || `${formatIso(periodFrom())} – ${formatIso(periodTo())}`;
    const years = periodLabel ? [{ id: periodLabel, name: periodLabel }] : [];
    if (!filters.month && months.length) filters.month = months[months.length - 1].id;
    if (!filters.year && years.length) filters.year = years[years.length - 1].id;
    if (!filters.day) filters.day = defaultViewDate();
    if (months.length && !months.some((m) => m.id === filters.month)) filters.month = months[months.length - 1].id;
    if (years.length && !years.some((y) => y.id === filters.year)) filters.year = years[years.length - 1].id;
    ensurePivotPeriodRange();
    const dayEl = $("flt-day");
    if (dayEl && dayEl.value !== filters.day) dayEl.value = filters.day || "";
    mountFilter("flt-month", months, "month", false, renderMonthPivot);
    mountFilter("flt-year", years, "year", false, renderYearPivot);
    renderMonthPivot();
    renderYearPivot();
    renderDayPivot();
    renderPeriodPivot();
  }

  function viewMonthsInRange(df, dt) {
    const keys = new Set();
    datesWithRows(df, dt).forEach((d) => keys.add(d.slice(0, 7)));
    if (df) keys.add(df.slice(0, 7));
    return [...keys]
      .filter((k) => k.length === 7 && (!df || k >= df.slice(0, 7)) && (!dt || k <= dt.slice(0, 7)))
      .sort();
  }

  function viewMonths() {
    return viewMonthsInRange(periodFrom(), periodTo());
  }

  function monthLabel(ym) {
    const names = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
    const [y, m] = ym.split("-");
    return `${names[Number(m) - 1]}-${String(y).slice(2)}`;
  }

  function money(n) {
    return Number(n || 0).toLocaleString("en-IN", { maximumFractionDigits: 2 });
  }

  function accountLines(bal) {
    return accountsList()
      .map((a) => `${a.name} ${money(bal[a.id] || 0)}`)
      .join(" · ");
  }

  function renderPivotBlockHtml(block, title) {
    const inc = (block.incomePages || []).map((g) => {
      const rows = (g.items || []).map((it) => `<tr><td>${it.name}</td><td>${it.count}</td><td>${money(it.amount)}</td></tr>`).join("");
      return `<div class="pivot-group"><h4>${g.name} · ${g.count} · ${money(g.amount)}</h4>
        <table><thead><tr><th>Item</th><th>${t("colCount") || "Count"}</th><th>${t("colAmount") || "Amount"}</th></tr></thead>
        <tbody>${rows || `<tr><td colspan="3" class="muted">${t("noRows")}</td></tr>`}</tbody></table></div>`;
    }).join("");
    const exp = (block.expensePages || []).map((g) => {
      const rows = (g.items || []).map((it) => `<tr><td>${it.name}</td><td>${it.count}</td><td>${money(it.amount)}</td></tr>`).join("");
      return `<div class="pivot-group"><h4>${g.name} · ${g.count} · ${money(g.amount)}</h4>
        <table><thead><tr><th>Item</th><th>${t("colCount") || "Count"}</th><th>${t("colAmount") || "Amount"}</th></tr></thead>
        <tbody>${rows || `<tr><td colspan="3" class="muted">${t("noRows")}</td></tr>`}</tbody></table></div>`;
    }).join("");
    return `<div class="pivot-block">
      <h3>${title || ""}</h3>
      <div class="boxes">
        <div class="box"><h4>${t("opening")}</h4><div class="n">${money(block.openingTotal)}</div><small>${accountLines(block.opening)}</small></div>
        <div class="box"><h4>${t("income")}</h4><div class="n">${money(block.income)}</div></div>
        <div class="box"><h4>${t("expenses")}</h4><div class="n">${money(block.expense)}</div></div>
        <div class="box green"><h4>${t("closing")}</h4><div class="n">${money(block.closingTotal)}</div><small>${accountLines(block.closing)}</small></div>
      </div>
      <div class="split">
        <div><h3>${t("income")}</h3>${inc || `<p class="muted">${t("noRows")}</p>`}</div>
        <div><h3>${t("expenses")}</h3>${exp || `<p class="muted">${t("noRows")}</p>`}</div>
      </div>
    </div>`;
  }

  function monthBounds(ym) {
    const [y, m] = ym.split("-").map(Number);
    const last = new Date(y, m, 0).getDate();
    return [`${ym}-01`, `${ym}-${String(last).padStart(2, "0")}`];
  }

  function renderMonthPivot() {
    if (!state) return;
    const root = $("month-pivot-root");
    if (!root) return;
    const ym = filters.month;
    if (!ym) { root.innerHTML = ""; return; }
    const df = periodFrom();
    const dt = periodTo();
    const [ms, me] = monthBounds(ym);
    const d0 = df && ms < df ? df : ms;
    const d1 = dt && me > dt ? dt : me;
    if (d1 < d0) { root.innerHTML = ""; return; }
    const block = pivotBlock(d0, d1);
    let html = renderPivotBlockHtml(block, monthLabel(ym));
    const days = datesWithRows(d0, d1);
    if (days.length) {
      html += `<div class="pivot-days"><h3 class="pivot-section-title">${t("daysSection")}</h3>` + days.map((day) => {
        return `<div class="pivot-day">${renderPivotBlockHtml(pivotBlock(day, day), formatIso(day) || day)}</div>`;
      }).join("") + `</div>`;
    }
    root.innerHTML = html;
  }

  function renderDayPivot() {
    if (!state) return;
    const root = $("day-pivot-root");
    if (!root) return;
    if (!filters.day) filters.day = defaultViewDate();
    const day = (filters.day || "").slice(0, 10);
    if (!day) { root.innerHTML = ""; return; }
    root.innerHTML = renderPivotBlockHtml(pivotBlock(day, day), formatIso(day) || day);
  }

  function renderYearPivot() {
    if (!state) return;
    const root = $("year-pivot-root");
    if (!root) return;
    const df = periodFrom();
    const dt = periodTo();
    const block = pivotBlock(df, dt);
    let html = renderPivotBlockHtml(block, $("fy-line").textContent || `${formatIso(df)} – ${formatIso(dt)}`);
    const months = viewMonths();
    if (months.length) {
      html += `<div class="pivot-months"><h3 class="pivot-section-title">${t("monthsSection")}</h3>`;
      months.forEach((ym) => {
        const [ms, me] = monthBounds(ym);
        const d0 = df && ms < df ? df : ms;
        const d1 = dt && me > dt ? dt : me;
        if (d1 < d0) return;
        html += renderPivotBlockHtml(pivotBlock(d0, d1), monthLabel(ym));
      });
      html += `</div>`;
    }
    root.innerHTML = html;
  }

  function renderPeriodPivot() {
    if (!state) return;
    const root = $("period-pivot-root");
    if (!root) return;
    ensurePivotPeriodRange();
    const df = (filters.periodFrom || "").slice(0, 10);
    const dt = (filters.periodTo || "").slice(0, 10);
    if (!df || !dt || dt < df) {
      root.innerHTML = "";
      return;
    }
    const block = pivotBlock(df, dt);
    let html = renderPivotBlockHtml(block, `${formatIso(df)} – ${formatIso(dt)}`);
    const months = viewMonthsInRange(df, dt);
    if (months.length) {
      html += `<div class="pivot-months"><h3 class="pivot-section-title">${t("monthsSection")}</h3>`;
      months.forEach((ym) => {
        const [ms, me] = monthBounds(ym);
        const d0 = ms < df ? df : ms;
        const d1 = me > dt ? dt : me;
        if (d1 < d0) return;
        html += renderPivotBlockHtml(pivotBlock(d0, d1), monthLabel(ym));
      });
      html += `</div>`;
    }
    root.innerHTML = html;
  }

  function ensureStateExtras() {
    if (!state.accounts) state.accounts = accountsList();
    if (!state.paymentMethods) state.paymentMethods = paymentMethodsList();
    if (!state.pages) state.pages = [];
    if (!state.rows || typeof state.rows !== "object") state.rows = {};
  }

  function panelIdForPageId(pageId) {
    if (pageId === "expenseItems") return "items";
    return pageId;
  }

  function pageIdFromPanel(panelId) {
    if (panelId === "items") return "expenseItems";
    return panelId;
  }

  function pageDisplayName(page) {
    if (!page) return "";
    if (page.id === "poojas") return t("tabPoojas");
    if (page.id === "expenseItems") return t("tabItems");
    if (page.id === "orders") return t("tabOrders");
    if (page.id === "expenses") return t("tabExpenses");
    return page.name || page.id;
  }

  function isItemKind(kind) {
    return kind === "incomeItems" || kind === "expenseItems";
  }

  function isEntryKind(kind) {
    return kind === "incomeEntries" || kind === "expenseEntries";
  }

  function sectionForPanel(panelId) {
    if (panelId === "accounts" || panelId === "payments") return "payments";
    if (panelId === "pivots") return "pivots";
    const page = pageById(pageIdFromPanel(panelId));
    if (page) {
      if (isItemKind(page.kind) || isEntryKind(page.kind)) {
        return page.kind.startsWith("income") ? "income" : "expense";
      }
    }
    if (panelId === "poojas" || panelId === "orders") return "income";
    if (panelId === "items" || panelId === "expenses") return "expense";
    return activeSection || "income";
  }

  function buildPageGroups(section) {
    if (section === "payments") {
      return [
        { id: "accounts", label: t("tabAccounts"), pages: [{ id: "accounts", name: t("tabAccounts"), kind: "accounts" }] },
        { id: "payments", label: t("tabPayments"), pages: [{ id: "payments", name: t("tabPayments"), kind: "payments" }] },
      ];
    }
    if (section === "pivots") return [];
    const itemKind = section === "income" ? "incomeItems" : "expenseItems";
    const entryKind = section === "income" ? "incomeEntries" : "expenseEntries";
    const pages = (state && state.pages) || [];
    const items = pages.filter((p) => p.kind === itemKind);
    const entries = pages.filter((p) => p.kind === entryKind);
    const used = new Set();
    const groups = [];
    items.forEach((item) => {
      const linked = entries.filter((e) => e.sourcePageId === item.id);
      linked.forEach((e) => used.add(e.id));
      groups.push({
        id: item.id,
        label: pageDisplayName(item),
        pages: [item, ...linked],
      });
    });
    entries.forEach((entry) => {
      if (used.has(entry.id)) return;
      groups.push({
        id: "orphan:" + entry.id,
        label: pageDisplayName(entry),
        pages: [entry],
      });
    });
    return groups;
  }

  function findGroupForPanel(section, panelId) {
    const groups = buildPageGroups(section);
    const pageId = pageIdFromPanel(panelId);
    return groups.find((g) => g.pages.some((p) => p.id === pageId || panelIdForPageId(p.id) === panelId)) || groups[0] || null;
  }

  function showPanel(panelId) {
    document.querySelectorAll(".panel").forEach((p) => p.classList.remove("on"));
    const panel = document.getElementById("tab-" + panelId);
    if (panel) panel.classList.add("on");
    if (panelId === "pivots") renderPivots();
  }

  function renderNav() {
    const sectionBar = $("section-bar");
    const subHost = $("subtab-bar");
    if (sectionBar) {
      sectionBar.querySelectorAll("[data-section]").forEach((b) => {
        b.classList.toggle("on", b.dataset.section === activeSection);
      });
    }
    if (!subHost) return;
    subHost.innerHTML = "";
    if (activeSection === "pivots") {
      subHost.classList.add("hidden");
      return;
    }
    subHost.classList.remove("hidden");
    const groups = buildPageGroups(activeSection);
    if (!groups.length) return;

    let group = groups.find((g) => g.id === activeGroup) || findGroupForPanel(activeSection, activeTab) || groups[0];
    activeGroup = group.id;

    const groupRow = document.createElement("div");
    groupRow.className = "nav-groups";
    groups.forEach((g) => {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "subtab" + (g.id === activeGroup ? " on" : "");
      btn.dataset.group = g.id;
      btn.textContent = g.label;
      btn.addEventListener("click", () => switchGroup(g.id));
      groupRow.appendChild(btn);
    });
    subHost.appendChild(groupRow);

    group = groups.find((g) => g.id === activeGroup) || group;
    if (group.pages.length > 1) {
      const pageRow = document.createElement("div");
      pageRow.className = "nav-pages";
      group.pages.forEach((p) => {
        const panelId = panelIdForPageId(p.id);
        const btn = document.createElement("button");
        btn.type = "button";
        btn.className = "page-switch" + (panelId === activeTab ? " on" : "");
        btn.dataset.tab = panelId;
        const isItem = isItemKind(p.kind);
        const isEntry = isEntryKind(p.kind);
        if (isItem && group.pages.length === 2 && group.pages.some((x) => isEntryKind(x.kind))) {
          btn.textContent = t("navItems");
          btn.title = pageDisplayName(p);
        } else if (isEntry && group.pages.filter((x) => isEntryKind(x.kind)).length === 1 && group.pages.some((x) => isItemKind(x.kind))) {
          btn.textContent = t("navEntries");
          btn.title = pageDisplayName(p);
        } else {
          btn.textContent = pageDisplayName(p);
        }
        btn.addEventListener("click", () => switchTab(panelId));
        pageRow.appendChild(btn);
      });
      subHost.appendChild(pageRow);
    }
  }

  function switchSection(section) {
    activeSection = section;
    if (section === "pivots") {
      activeGroup = "";
      activeTab = "pivots";
      showPanel("pivots");
      renderNav();
      return;
    }
    const groups = buildPageGroups(section);
    const current = groups.find((g) => g.id === activeGroup)
      || findGroupForPanel(section, activeTab)
      || groups[0];
    if (!current) {
      activeGroup = "";
      renderNav();
      return;
    }
    activeGroup = current.id;
    const keep = current.pages.find((p) => panelIdForPageId(p.id) === activeTab);
    const next = keep || current.pages.find((p) => isEntryKind(p.kind)) || current.pages[0];
    activeTab = panelIdForPageId(next.id);
    renderCustomPages();
    showPanel(activeTab);
    renderNav();
  }

  function switchGroup(groupId) {
    const groups = buildPageGroups(activeSection);
    const group = groups.find((g) => g.id === groupId) || groups[0];
    if (!group) return;
    activeGroup = group.id;
    const keep = group.pages.find((p) => panelIdForPageId(p.id) === activeTab);
    const next = keep || group.pages.find((p) => isEntryKind(p.kind)) || group.pages[0];
    activeTab = panelIdForPageId(next.id);
    renderCustomPages();
    showPanel(activeTab);
    renderNav();
  }

  function switchTab(tabId) {
    activeTab = tabId;
    activeSection = sectionForPanel(tabId);
    const group = findGroupForPanel(activeSection, tabId);
    if (group) activeGroup = group.id;
    renderCustomPages();
    showPanel(tabId);
    renderNav();
  }

  function renderAccounts() {
    const body = $("account-body");
    if (!body || !state) return;
    body.innerHTML = "";
    (state.accounts || []).forEach((acc) => {
      const tr = document.createElement("tr");
      const name = document.createElement("input");
      name.value = acc.name || "";
      name.addEventListener("change", () => {
        acc.name = name.value.trim() || acc.name;
        scheduleSave();
        paintOpening();
        renderPayments();
        renderPivots();
      });
      const del = document.createElement("button");
      del.className = "btn danger";
      del.textContent = t("delete");
      del.disabled = !!acc.locked;
      del.addEventListener("click", () => {
        if (acc.locked) return;
        state.accounts = state.accounts.filter((a) => a.id !== acc.id);
        scheduleSave();
        renderAccounts();
        paintOpening();
        renderPivots();
      });
      const td = (n) => { const c = document.createElement("td"); c.appendChild(n); return c; };
      tr.append(td(name), td(del));
      body.appendChild(tr);
    });
  }

  function renderPayments() {
    const body = $("payment-body");
    if (!body || !state) return;
    hideCombo();
    body.innerHTML = "";
    const accOpts = accountsList().map((a) => ({ id: a.id, name: a.name || a.id }));
    (state.paymentMethods || []).forEach((m) => {
      const tr = document.createElement("tr");
      const name = document.createElement("input");
      name.value = m.name || "";
      name.addEventListener("change", () => {
        m.name = name.value.trim() || m.name;
        scheduleSave();
        renderOrders();
        renderExpenses();
        renderCustomPages();
        renderPivots();
      });
      const acc = combo(accOpts, m.accountId || "bank", (id) => {
        m.accountId = id;
        scheduleSave();
        paintOpening();
        renderPivots();
      });
      const del = document.createElement("button");
      del.className = "btn danger";
      del.textContent = t("delete");
      del.disabled = !!m.locked;
      del.addEventListener("click", () => {
        if (m.locked) return;
        state.paymentMethods = state.paymentMethods.filter((x) => x.id !== m.id);
        scheduleSave();
        renderPayments();
      });
      const td = (n) => { const c = document.createElement("td"); c.appendChild(n); return c; };
      tr.append(td(name), td(acc), td(del));
      body.appendChild(tr);
    });
  }

  function renderDynamicTabs() {
    renderNav();
  }

  function renderCustomPages(opts) {
    const host = $("custom-panels");
    if (!host || !state) return;
    const skip = new Set((opts && opts.skipIds) || []);
    const active = document.activeElement;
    const focused = !opts || !opts.rebuildFocused
      ? (active && active.closest && host.contains(active) ? active.closest("[data-page-id]") : null)
      : null;
    if (focused) skip.add(focused.dataset.pageId);
    const held = new Map();
    host.querySelectorAll("[data-page-id]").forEach((sec) => {
      if (!skip.has(sec.dataset.pageId)) return;
      sec.remove();
      held.set(sec.dataset.pageId, sec);
    });
    host.innerHTML = "";
    (state.pages || []).forEach((page) => {
      // Poojas, expense items, orders and expenses have their own panels. Donation types
      // and donations are builtin too, but they have no panel of their own, so draw them here.
      if (["poojas", "expenseItems", "orders", "expenses"].includes(page.id)) return;
      if (held.has(page.id)) {
        host.appendChild(held.get(page.id));
        return;
      }
      const section = document.createElement("section");
      section.id = "tab-" + page.id;
      section.className = "panel" + (activeTab === page.id ? " on" : "");
      section.dataset.pageId = page.id;
      const head = document.createElement("div");
      head.className = "panel-head";
      const title = document.createElement("h2");
      title.textContent = page.name || page.id;
      head.appendChild(title);
      const actions = document.createElement("div");
      actions.className = "panel-actions";
      const editBtn = document.createElement("button");
      editBtn.type = "button";
      editBtn.className = "btn";
      editBtn.textContent = "Edit columns";
      editBtn.addEventListener("click", () => openEditColumns(page.id));
      if (!page.builtin) {
        const renameBtn = document.createElement("button");
        renameBtn.type = "button";
        renameBtn.className = "btn";
        renameBtn.textContent = "Edit page";
        renameBtn.addEventListener("click", () => openEditPage(page.id));
        const removeBtn = document.createElement("button");
        removeBtn.type = "button";
        removeBtn.className = "btn danger";
        removeBtn.textContent = "Remove page";
        removeBtn.addEventListener("click", () => removePage(page.id));
        actions.append(renameBtn, removeBtn);
      }
      const addBtn = document.createElement("button");
      addBtn.type = "button";
      addBtn.className = "btn primary";
      addBtn.textContent = "+ Add";
      addBtn.dataset.addEntry = isEntryKind(page.kind) ? "1" : "";
      if (isEntryKind(page.kind) && !canAddEntryRow()) {
        addBtn.disabled = true;
        addBtn.title = t("addOnlyDaily");
      }
      addBtn.addEventListener("click", () => addCustomRow(page));
      actions.append(editBtn, addBtn);
      head.appendChild(actions);
      const viewBar = document.createElement("div");
      if (isEntryKind(page.kind)) {
        viewBar.className = "entry-view-bar";
        viewBar.dataset.entryViewBar = page.id;
      }
      const wrap = document.createElement("div");
      wrap.className = "table-wrap";
      const table = document.createElement("table");
      const thead = document.createElement("thead");
      const cols = page.columns || [];
      const isItem = page.kind === "incomeItems" || page.kind === "expenseItems";
      const isEntry = page.kind === "incomeEntries" || page.kind === "expenseEntries";
      thead.innerHTML = `<tr>${isEntry ? "<th>Sl</th>" : ""}${cols.map((c) => `<th>${escAttr(c.label || c.key)}</th>`).join("")}<th></th></tr>`;
      const tbody = document.createElement("tbody");
      const rows = pageRows(page);
      let entrySl = 0;
      rows.forEach((row) => {
        if (isEntry && !(entryDateMatches(row.date) && inView(row.date))) return;
        if (isEntry) entrySl += 1;
        const tr = document.createElement("tr");
        if (isEntry) ensureQuantity(page, row);
        if (isEntry) {
          const slTd = document.createElement("td");
          slTd.textContent = String(entrySl);
          tr.appendChild(slTd);
        }
        cols.forEach((col) => {
          const td = document.createElement("td");
          if (col.role === "quantity" || col.key === "quantity") {
            const inp = document.createElement("input");
            inp.type = "number";
            inp.min = "0";
            inp.step = "any";
            inp.value = row.quantity === "" || row.quantity == null ? "" : row.quantity;
            inp.addEventListener("input", () => {
              row.quantity = inp.value === "" ? "" : Number(inp.value);
              applyQuantityToAmount(page, row);
              scheduleSave();
            });
            inp.addEventListener("change", () => {
              row.quantity = inp.value === "" ? "" : Number(inp.value);
              applyQuantityToAmount(page, row);
              scheduleSave();
              renderCustomPages();
            });
            td.appendChild(inp);
          } else if (col.readonly && col.role !== "amount") {
            const inp = document.createElement("input");
            inp.readOnly = true;
            inp.value = row[col.key] == null ? "" : row[col.key];
            td.appendChild(inp);
          } else if (col.combo === "items") {
            const opts = pageRows(page.sourcePageId || "").map(itemOption);
            td.appendChild(combo(opts, row[col.key], (id) => {
              row[col.key] = id;
              syncEntryFromItem(page, row);
              scheduleSave();
              later(() => renderCustomPages({ rebuildFocused: true }));
            }));
          } else if (col.combo === "frequency") {
            td.appendChild(combo(
              namesToOptions(meta.frequencies || ["one", "day", "month", "year", "duration"]),
              row[col.key] || "one",
              (id) => {
                row[col.key] = id;
                if (id === "one") row.duplicatesAllowed = true;
                scheduleSave();
                later(() => renderCustomPages({ rebuildFocused: true }));
              }
            ));
          } else if (col.combo === "payment") {
            td.appendChild(combo(paymentOptions(), row[col.key] || "Cash", (id) => {
              row[col.key] = id;
              scheduleSave();
            }));
          } else if (col.combo === "nakshathra") {
            td.appendChild(combo(namesToOptions(meta.nakshathras || []), row[col.key] || "", (id) => {
              row[col.key] = id;
              scheduleSave();
            }, { allowEmpty: true, emptyLabel: "" }));
          } else if (col.role === "variable" || col.key === "variable" || col.key === "duplicatesAllowed") {
            const inp = document.createElement("input");
            inp.type = "checkbox";
            inp.checked = !!row[col.key];
            inp.addEventListener("change", () => {
              row[col.key] = inp.checked;
              scheduleSave();
            });
            td.appendChild(inp);
          } else {
            const inp = document.createElement("input");
            if (col.role === "date" || col.key === "date") inp.type = "date";
            else if (col.role === "price" || col.role === "amount" || col.role === "quantity" || col.key === "price" || col.key === "amount" || col.key === "quantity") {
              inp.type = "number";
              inp.step = col.role === "quantity" || col.key === "quantity" ? "any" : "0.01";
            }
            let val = row[col.key];
            if (col.role === "name" || col.key === "name") val = displayName(row);
            else if (col.role === "person") val = personLabel(row[col.key] || "", row[mlKeyFor(col.key)] || "");
            inp.value = val == null ? "" : val;
            const refreshOthers = isItem
              || col.combo === "items"
              || col.role === "quantity" || col.key === "quantity"
              || col.role === "amount" || col.key === "amount"
              || col.role === "price" || col.key === "price";
            inp.addEventListener("input", () => {
              commitCustomField(page, row, col, inp.value);
              scheduleSave();
            });
            inp.addEventListener("change", () => {
              commitCustomField(page, row, col, inp.value);
              scheduleSave();
              if (!refreshOthers) return;
              renderCustomPages(isItem ? { skipIds: [page.id] } : null);
            });
            td.appendChild(inp);
          }
          tr.appendChild(td);
        });
        const delTd = document.createElement("td");
        const del = document.createElement("button");
        del.className = "btn danger";
        del.textContent = t("delete");
        del.addEventListener("click", () => {
          setPageRows(page, pageRows(page).filter((r) => r.id !== row.id));
          scheduleSave();
          renderCustomPages();
        });
        delTd.appendChild(del);
        tr.appendChild(delTd);
        tbody.appendChild(tr);
      });
      table.append(thead, tbody);
      wrap.appendChild(table);
      if (isEntry) {
        section.append(head, viewBar, wrap);
        mountEntryViewBar(viewBar);
      } else {
        section.append(head, wrap);
      }
      host.appendChild(section);
    });
    syncEntryAddButtons();
  }

  function addCustomRow(page) {
    const rows = pageRows(page);
    if (page.kind === "incomeItems" || page.kind === "expenseItems") {
      rows.push({
        id: nextSerial(rows),
        name: "New item",
        nameMl: autoMl("New item"),
        price: 0,
        variable: true,
        frequency: "one",
        duplicatesAllowed: true,
      });
    } else {
      if (!canAddEntryRow()) {
        showBanner(t("addOnlyDaily"), true);
        return;
      }
      const today = entryAddDate();
      const source = pageRows(page.sourcePageId || "");
      const first = source[0];
      const row = {
        id: nextSerial(rows),
        date: today,
        [itemKeyForPage(page)]: first ? first.id : "",
        quantity: 1,
        amount: first ? Number(first.price || 0) : 0,
        name: "",
        person: "",
        nakshathra: "",
        paymentMode: "Cash",
        remarks: "",
      };
      syncEntryFromItem(page, row);
      rows.push(row);
      expandRangeToIncludeDate(today);
    }
    scheduleSave();
    renderCustomPages();
  }

  function openModal(title, bodyHtml, onOk) {
    $("modal-title").textContent = title;
    $("modal-body").innerHTML = bodyHtml;
    $("modal").classList.remove("hidden");
    modalAction = onOk;
  }
  function closeModal() {
    $("modal").classList.add("hidden");
    modalAction = null;
  }

  function openEditColumns(pageId) {
    const page = pageById(pageId);
    if (!page) return;
    const extras = (page.columns || []).filter((c) => !c.locked);
    const chips = extras.map((c) =>
      `<span class="chip" data-key="${c.key}">${c.label || c.key}<button type="button" data-remove="${c.key}">×</button></span>`
    ).join("");
    openModal("Edit columns", `
      <p class="muted">Locked basics stay. Add or remove extra text columns only.</p>
      <div class="chip-row" id="col-chips">${chips || '<span class="muted">No extras</span>'}</div>
      <label class="modal-field"><span>New column name</span><input id="new-col-name" type="text" /></label>
      <button type="button" class="btn" id="btn-add-col">+ Add column</button>
    `, () => {
      scheduleSave();
      renderAll();
      closeModal();
    });
    const body = $("modal-body");
    body.querySelector("#btn-add-col").addEventListener("click", () => {
      const name = (body.querySelector("#new-col-name").value || "").trim();
      if (!name) return;
      const key = name.replace(/[^A-Za-z0-9]+/g, "_") || uid();
      if ((page.columns || []).some((c) => c.key === key)) return;
      page.columns = page.columns || [];
      page.columns.push({ id: key, key, label: name, locked: false, role: "", combo: "", readonly: false });
      body.querySelector("#new-col-name").value = "";
      openEditColumns(pageId);
    });
    body.querySelectorAll("[data-remove]").forEach((btn) => {
      btn.addEventListener("click", () => {
        const key = btn.getAttribute("data-remove");
        if (!confirm("Remove column " + key + "?")) return;
        page.columns = (page.columns || []).filter((c) => c.key !== key);
        pageRows(page).forEach((row) => { delete row[key]; });
        openEditColumns(pageId);
      });
    });
  }

  function openEditPage(pageId) {
    const page = pageById(pageId);
    if (!page || page.builtin) return;
    openModal("Edit page", `
      <label class="modal-field"><span>Name</span>
        <input id="edit-page-name" type="text" value="${escAttr(page.name || "")}" />
      </label>
    `, () => {
      const name = ($("edit-page-name").value || "").trim();
      if (!name) return;
      page.name = name;
      const fixedSheet = { poojas: 1, expenseItems: 1, donationTypes: 1, orders: 1, donations: 1, expenses: 1 };
      if (!fixedSheet[page.id]) page.sheet = uniqueSheet(name, page.id);
      scheduleSave();
      closeModal();
      renderAll();
    });
  }
  function removePage(pageId) {
    const page = pageById(pageId);
    if (!page || page.builtin) return;
    const users = (state.pages || []).filter((p) => p.sourcePageId === page.id);
    if (users.length) {
      showBanner(users.map((p) => p.name || p.id).join(", ") + " uses this page. Remove that page first.", true);
      return;
    }
    if (!confirm("Remove " + (page.name || "this page") + " and its rows?")) return;
    state.pages = (state.pages || []).filter((p) => p.id !== page.id);
    const fixedRows = {
      poojas: "poojas", expenseItems: "expenseItems", donationTypes: "donationTypes",
      orders: "orders", donations: "donations", expenses: "expenses",
    };
    if (fixedRows[page.id]) state[fixedRows[page.id]] = [];
    else if (state.rows) delete state.rows[page.id];
    if (activeTab === page.id || activeGroup === page.id) {
      activeSection = (page.kind || "").startsWith("income") ? "income" : "expense";
      activeTab = activeSection === "income" ? "poojas" : "items";
      activeGroup = activeTab === "items" ? "expenseItems" : "poojas";
    }
    scheduleSave();
    renderAll();
  }
  function openAddPage() {
    openModal("Add page", `
      <label class="modal-field"><span>Name</span><input id="new-page-name" type="text" /></label>
      <label class="modal-field"><span>Type</span>
        <select id="new-page-kind">
          <option value="incomeItems">Income items</option>
          <option value="expenseItems">Expense items</option>
          <option value="incomeEntries">Income entries</option>
          <option value="expenseEntries">Expense entries</option>
        </select>
      </label>
      <label class="modal-field hidden" id="source-wrap"><span>Source item page</span>
        <select id="new-page-source"></select>
      </label>
    `, () => {
      const name = ($("new-page-name").value || "").trim();
      const kind = $("new-page-kind").value;
      if (!name) return;
      const page = {
        id: uniquePageKey(name),
        name,
        kind,
        sheet: "",
        builtin: false,
        sourcePageId: "",
        columns: [],
      };
      if (kind === "incomeItems" || kind === "expenseItems") {
        page.columns = [
          { id: "name", key: "name", label: "Name", locked: true, role: "name" },
          { id: "price", key: "price", label: "Price", locked: true, role: "price" },
          { id: "variable", key: "variable", label: "Variable", locked: true, role: "variable" },
        ];
        if (kind === "incomeItems") {
          page.columns.push(
            { id: "frequency", key: "frequency", label: "Frequency", locked: true, role: "frequency", combo: "frequency" },
            { id: "duplicatesAllowed", key: "duplicatesAllowed", label: "Duplicates allowed", locked: true, role: "duplicates" }
          );
        }
      } else {
        page.sourcePageId = $("new-page-source").value || "";
        page.columns = [
          { id: "date", key: "date", label: "Date", locked: true, role: "date" },
          { id: "itemId", key: "itemId", label: "Item", locked: true, role: "item", combo: "items" },
          { id: "quantity", key: "quantity", label: "Qty", locked: true, role: "quantity" },
          { id: "amount", key: "amount", label: "Amount", locked: true, role: "amount" },
          { id: kind === "expenseEntries" ? "person" : "name", key: kind === "expenseEntries" ? "person" : "name", label: kind === "expenseEntries" ? "Person" : "Name", locked: true, role: "person" },
          { id: "nakshathra", key: "nakshathra", label: "Nakshathra", locked: true, role: "nakshathra", combo: "nakshathra" },
          { id: "paymentMode", key: "paymentMode", label: "Payment", locked: true, role: "payment", combo: "payment" },
        ];
        if (kind === "expenseEntries") {
          page.columns.push({ id: "remarks", key: "remarks", label: "Remarks", locked: true, role: "remarks" });
        }
      }
      page.sheet = page.sheet || uniqueSheet(name, page.id);
      state.pages.push(page);
      state.rows[page.id] = [];
      scheduleSave();
      closeModal();
      renderAll();
      activeSection = page.kind.startsWith("income") ? "income" : "expense";
      switchTab(panelIdForPageId(page.id));
    });
    const kindSel = $("new-page-kind");
    const wrap = $("source-wrap");
    function sourceOptions(kind) {
      const want = kind === "expenseEntries" ? "expenseItems" : "incomeItems";
      return (state.pages || []).filter((p) => p.kind === want)
        .map((p) => `<option value="${p.id}">${p.name}</option>`).join("");
    }
    function syncSource() {
      const entries = kindSel.value === "incomeEntries" || kindSel.value === "expenseEntries";
      wrap.classList.toggle("hidden", !entries);
      if (entries) $("new-page-source").innerHTML = sourceOptions(kindSel.value);
    }
    kindSel.addEventListener("change", syncSource);
    syncSource();
  }

  function renderAll() {
    if (!state) return;
    ensureStateExtras();
    ensureMlNames();
    ensureEntryView();
    applyI18n();
    $("set-from").value = state.settings.dateFrom || "";
    $("set-to").value = state.settings.dateTo || "";
    paintOpening();
    renderPoojas();
    renderItems();
    renderOrders();
    renderExpenses();
    renderCustomPages();
    mountAllEntryViewBars();
    renderAccounts();
    renderPayments();
    renderPivots();
    if (!activeTab || !document.getElementById("tab-" + activeTab)) {
      activeSection = "income";
      activeTab = "poojas";
      activeGroup = "poojas";
    } else {
      activeSection = sectionForPanel(activeTab);
      const g = findGroupForPanel(activeSection, activeTab);
      if (g) activeGroup = g.id;
    }
    showPanel(activeTab);
    renderNav();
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

  const sectionBar = document.getElementById("section-bar");
  if (sectionBar) {
    sectionBar.addEventListener("click", (ev) => {
      if (ev.target.closest("#btn-add-page")) return;
      const btn = ev.target.closest("[data-section]");
      if (!btn || !btn.dataset.section) return;
      switchSection(btn.dataset.section);
    });
  }
  document.querySelectorAll("[data-edit-columns]").forEach((btn) => {
    btn.addEventListener("click", () => openEditColumns(btn.getAttribute("data-edit-columns")));
  });
  $("btn-add-page").addEventListener("click", () => openAddPage());
  $("add-account").addEventListener("click", () => {
    const name = prompt("Account name");
    if (!name) return;
    const id = name.toLowerCase().replace(/[^a-z0-9]+/g, "-") || uid();
    state.accounts.push({ id, name: name.trim(), locked: false });
    scheduleSave();
    renderAccounts();
    paintOpening();
  });
  $("add-payment").addEventListener("click", () => {
    const name = prompt("Payment method name");
    if (!name) return;
    state.paymentMethods.push({
      id: name.trim(),
      name: name.trim(),
      accountId: "bank",
      locked: false,
    });
    scheduleSave();
    renderPayments();
  });
  $("modal-cancel").addEventListener("click", () => closeModal());
  $("modal-ok").addEventListener("click", () => {
    if (typeof modalAction === "function") modalAction();
    else closeModal();
  });

  $("add-pooja").addEventListener("click", () => {
    const en = "New pooja";
    state.poojas.push({
      id: uid(),
      name: en,
      nameMl: autoMl(en),
      frequency: "day",
      price: 0,
      variable: true,
      duplicatesAllowed: true,
    });
    scheduleSave();
    renderPoojas();
  });
  $("add-item").addEventListener("click", () => {
    const en = "New expense";
    state.expenseItems.push({ id: uid(), name: en, nameMl: autoMl(en), price: 0, variable: true });
    scheduleSave();
    renderItems();
  });
  $("add-order").addEventListener("click", () => {
    if (!canAddEntryRow()) {
      showBanner(t("addOnlyDaily"), true);
      return;
    }
    const today = entryAddDate();
    const firstPooja = state.poojas[0];
    state.orders.push({
      id: uid(),
      date: today,
      poojaId: firstPooja ? firstPooja.id : "",
      periodStart: today,
      periodEnd: today,
      quantity: 1,
      amount: firstPooja ? Number(firstPooja.price || 0) : 0,
      name: "",
      nakshathra: "",
      paymentMode: "Cash",
      refNumber: "",
      receiptNo: 0,
    });
    expandRangeToIncludeDate(today);
    scheduleSave();
    renderOrders();
  });
  $("add-expense").addEventListener("click", () => {
    if (!canAddEntryRow()) {
      showBanner(t("addOnlyDaily"), true);
      return;
    }
    const today = entryAddDate();
    const it = state.expenseItems[0];
    state.expenses.push({
      id: uid(),
      date: today,
      itemId: it ? it.id : "",
      quantity: 1,
      amount: it ? Number(it.price || 0) : 0,
      person: "",
      remarks: "",
      paymentMode: "Cash",
    });
    expandRangeToIncludeDate(today);
    scheduleSave();
    renderExpenses();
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
      renderOrders();
      renderExpenses();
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

  function downloadName(res, fallback) {
    const named = res.headers.get("X-Filename");
    if (named) return named;
    const dispo = res.headers.get("Content-Disposition") || "";
    const m = dispo.match(/filename="([^"]+)"/);
    return m ? m[1] : fallback;
  }

  async function responseError(res, fallback) {
    try {
      const data = await res.json();
      if (data && data.error) return data.error;
    } catch (_) {}
    return fallback;
  }

  // The packaged window is WebView2. A blob link click does not download there.
  // Export and Print already write the file under data/exports; save_copy opens
  // the Save dialog. Browser mode (dev) keeps the blob download.
  async function deliverWorkbook(res, fallbackName) {
    const name = downloadName(res, fallbackName);
    const save = window.pywebview && window.pywebview.api && window.pywebview.api.save_copy;
    if (save) {
      try { await res.blob(); } catch (_) {}
      hideBusy();
      const saved = await save(name);
      if (saved && saved.error) throw new Error(saved.error);
      return saved === true || !!(saved && saved.ok);
    }
    const blob = await res.blob();
    const a = document.createElement("a");
    a.href = URL.createObjectURL(blob);
    a.download = name;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(a.href), 4000);
    return true;
  }

  $("btn-export").addEventListener("click", async () => {
    try {
      await flushBeforeHeavy();
      showBusy(t("printing"));
      const res = await fetch("/api/export");
      if (!res.ok) throw new Error(await responseError(res, "Export failed"));
      if (await deliverWorkbook(res, "Temple_Export.xlsx")) showBanner(t("exported"));
    } catch (err) {
      showBanner(err.message, true);
    } finally {
      hideBusy();
    }
  });

  // ---- busy shield -----------------------------------------------------------
  function showBusy(text) {
    const el = $("busy-screen");
    if (!el) return;
    if ($("busy-text")) $("busy-text").textContent = text || t("working");
    el.classList.remove("hidden");
  }
  function hideBusy() {
    const el = $("busy-screen");
    if (el) el.classList.add("hidden");
  }

  async function flushBeforeHeavy() {
    if (dirty) await saveNow();
  }

  // ---- Print (Excel of the page on screen) -----------------------------------
  function activeEntryPageForPrint() {
    const p = pageById(activeTab);
    if (p && (p.kind === "incomeEntries" || p.kind === "expenseEntries")) return p;
    return ordersPage();
  }
  function pivotBlockToTables(block, caption) {
    const tables = [];
    const accHead = ["Account", t("colAmount")];
    const accRows = accountsList().map((a) => [a.name, Number(block.opening[a.id] || 0)]);
    tables.push({
      caption: `${caption} — ${t("opening")}`,
      headers: accHead,
      rows: accRows,
      numCols: [1],
      totals: ["", accRows.reduce((s, r) => s + Number(r[1] || 0), 0)],
    });
    (block.incomePages || []).forEach((g) => {
      tables.push({
        caption: `${caption} — ${g.name}`,
        headers: ["Item", t("colCount"), t("colAmount")],
        rows: (g.items || []).map((it) => [it.name, it.count, it.amount]),
        numCols: [1, 2],
        totals: ["Total", g.count, g.amount],
      });
    });
    (block.expensePages || []).forEach((g) => {
      tables.push({
        caption: `${caption} — ${g.name}`,
        headers: ["Item", t("colCount"), t("colAmount")],
        rows: (g.items || []).map((it) => [it.name, it.count, it.amount]),
        numCols: [1, 2],
        totals: ["Total", g.count, g.amount],
      });
    });
    const accClose = accountsList().map((a) => [a.name, Number(block.closing[a.id] || 0)]);
    tables.push({
      caption: `${caption} — ${t("closing")}`,
      headers: accHead,
      rows: accClose,
      numCols: [1],
      totals: ["", Number(block.closingTotal || 0)],
    });
    return tables;
  }
  function monthPivotRange(ym) {
    const df = periodFrom();
    const dt = periodTo();
    const [ms, me] = monthBounds(ym);
    const d0 = df && ms < df ? df : ms;
    const d1 = dt && me > dt ? dt : me;
    return d1 >= d0 ? [d0, d1] : null;
  }
  function printPivotSpec() {
    const temple = (state.settings && state.settings.templeName) || "";
    const df = periodFrom();
    const dt = periodTo();
    const mode = filters.pivotMode || "monthly";
    let tables = [];
    let title = t("secPivots") || "Pivots";
    if (mode === "monthly") {
      const ym = filters.month;
      if (!ym) return { sheet: "Pivots", title, subtitle: temple, tables: [] };
      const span = monthPivotRange(ym);
      if (!span) return { sheet: "Pivots", title, subtitle: temple, tables: [] };
      const [d0, d1] = span;
      title = `${title} · ${monthLabel(ym)}`;
      // Accounts are columns. The month is the first band; each active day is the same grid below it.
      const blocks = [{ caption: monthLabel(ym), from: d0, to: d1 }];
      datesWithRows(d0, d1).forEach((day) => {
        blocks.push({ caption: formatIso(day) || day, from: day, to: day });
      });
      return { sheet: "Pivots", title, subtitle: temple, layout: "accounts", blocks };
    } else if (mode === "yearly") {
      const periodLabel = $("fy-line") && $("fy-line").textContent
        ? $("fy-line").textContent
        : `${formatIso(df)} – ${formatIso(dt)}`;
      title = `${title} · ${periodLabel}`;
      tables = tables.concat(pivotBlockToTables(pivotBlock(df, dt), periodLabel));
      viewMonths().forEach((ym) => {
        const span = monthPivotRange(ym);
        if (!span) return;
        const [d0, d1] = span;
        tables = tables.concat(pivotBlockToTables(pivotBlock(d0, d1), monthLabel(ym)));
      });
    } else if (mode === "daily") {
      const day = (filters.day || defaultViewDate()).slice(0, 10);
      title = `${title} · ${formatIso(day) || day}`;
      tables = pivotBlockToTables(pivotBlock(day, day), formatIso(day) || day);
    } else if (mode === "period") {
      ensurePivotPeriodRange();
      const pf = (filters.periodFrom || "").slice(0, 10);
      const pt = (filters.periodTo || "").slice(0, 10);
      if (!pf || !pt || pt < pf) return { sheet: "Pivots", title, subtitle: temple, tables: [] };
      const periodLabel = `${formatIso(pf)} – ${formatIso(pt)}`;
      title = `${title} · ${periodLabel}`;
      tables = tables.concat(pivotBlockToTables(pivotBlock(pf, pt), periodLabel));
      viewMonthsInRange(pf, pt).forEach((ym) => {
        const span = monthPivotRange(ym);
        if (!span) return;
        const [d0, d1] = span;
        const md0 = d0 < pf ? pf : d0;
        const md1 = d1 > pt ? pt : d1;
        if (md1 < md0) return;
        tables = tables.concat(pivotBlockToTables(pivotBlock(md0, md1), monthLabel(ym)));
      });
    }
    return { sheet: "Pivots", title, subtitle: temple, tables };
  }
  function printSpec() {
    if (activeSection === "pivots") return printPivotSpec();
    // A compact, generic spec consumed by /api/print-excel: one table of the
    // entries on the active page within the current date range.
    const page = activeEntryPageForPrint();
    const cols = (page.columns || []).filter((c) => c.role !== "receipt" || true);
    const headers = ["Sl"].concat(cols.map((c) => c.label || c.key));
    const ikey = itemKeyForPage(page);
    const rows = pageRows(page)
      .filter((r) => !r.draft && entryDateMatches(r.date) && inPeriod(r.date))
      .map((r, i) =>
        [String(i + 1)].concat(cols.map((c) => {
          if (c.role === "item") {
            const it = findItem(page.sourcePageId || "", r[ikey]);
            return it ? displayName(it) : r[ikey] || "";
          }
          if (c.role === "person") return personLabel(r[c.key] || "", r[mlKeyFor(c.key)] || "");
          if (c.role === "name" || c.key === "name") return displayName(r);
          const v = r[c.key];
          return v == null ? "" : v;
        }))
      );
    return { sheet: page.name || "Print", title: page.name || "Print", headers, rows,
      tables: [{ headers, rows }] };
  }
  const printBtn = $("btn-print");
  if (printBtn) {
    printBtn.addEventListener("click", async () => {
      try {
        await flushBeforeHeavy();
        showBusy(t("printing"));
        const res = await fetch("/api/print-excel", {
          method: "POST",
          headers: { "Content-Type": "application/json" },
          body: JSON.stringify(printSpec()),
        });
        if (!res.ok) {
          let msg = "Print failed";
          try { msg = (await res.json()).error || msg; } catch (_) {}
          throw new Error(msg);
        }
        if (await deliverWorkbook(res, "Temple_Print.xlsx")) showBanner(t("exported"));
      } catch (err) {
        showBanner(err.message, true);
      } finally {
        hideBusy();
      }
    });
  }

  // ---- Combine Data ----------------------------------------------------------
  function showCombine() {
    $("combine-confirm").classList.remove("hidden");
    $("combine-result").classList.add("hidden");
    $("combine-screen").classList.remove("hidden");
  }
  function hideCombine() {
    $("combine-screen").classList.add("hidden");
  }
  const combineBtn = $("btn-combine");
  if (combineBtn) combineBtn.addEventListener("click", showCombine);
  const combineCancel = $("combine-cancel");
  if (combineCancel) combineCancel.addEventListener("click", hideCombine);
  const combineClose = $("combine-close");
  if (combineClose) combineClose.addEventListener("click", hideCombine);
  const combineFile = $("file-combine");
  if (combineFile) {
    combineFile.addEventListener("change", async () => {
      const file = combineFile.files && combineFile.files[0];
      combineFile.value = "";
      if (!file) return;
      try {
        await flushBeforeHeavy();
        showBusy(t("combining"));
        const fd = new FormData();
        fd.append("file", file, file.name);
        const data = await api("/api/combine", { method: "POST", body: fd });
        hideBusy();
        $("combine-confirm").classList.add("hidden");
        const res = $("combine-result");
        res.classList.remove("hidden");
        if (data.ok) {
          $("combine-result-title").textContent = t("combineDone");
          $("combine-result-body").innerHTML = "";
          applyPayload(data, { fromImport: true });
          renderAll();
        } else {
          $("combine-result-title").textContent = t("combineBlocked");
          const list = (data.incompatible || [])
            .map((p) => `<li><b>${p.check}</b>: ${p.here || "—"} ↔ ${p.other || "—"}</li>`)
            .join("");
          $("combine-result-body").innerHTML = list ? `<ul class="combine-list">${list}</ul>` : "";
        }
      } catch (err) {
        hideBusy();
        $("combine-confirm").classList.add("hidden");
        $("combine-result").classList.remove("hidden");
        $("combine-result-title").textContent = err.message || t("combineBlocked");
        $("combine-result-body").innerHTML = "";
      }
    });
  }

  $("btn-quit").addEventListener("click", async () => {
    await saveNow();
    try {
      await api("/api/quit", { method: "POST" });
    } catch (_) {}
    document.body.innerHTML = "<p style='padding:2rem;font-family:sans-serif'>" + t("quitMsg") + "</p>";
  });

  $("btn-create").addEventListener("click", async () => {
    try {
      applyPayload(await api("/api/create", { method: "POST" }));
      showApp();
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
      showApp();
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

  $("pivot-yearly").addEventListener("click", () => {
    setPivotMode("yearly");
    renderYearPivot();
  });
  $("pivot-monthly").addEventListener("click", () => {
    setPivotMode("monthly");
    renderMonthPivot();
  });
  $("pivot-daily").addEventListener("click", () => {
    setPivotMode("daily");
    renderDayPivot();
  });
  $("pivot-period").addEventListener("click", () => {
    setPivotMode("period");
    renderPeriodPivot();
  });
  const fltDay = $("flt-day");
  if (fltDay) {
    fltDay.addEventListener("change", () => {
      filters.day = (fltDay.value || "").slice(0, 10) || defaultViewDate();
      expandRangeToIncludeDate(filters.day);
      renderDayPivot();
    });
  }
  ["pivot-period-from", "pivot-period-to"].forEach((id) => {
    const el = $(id);
    if (!el) return;
    el.addEventListener("change", () => {
      filters.periodFrom = ($("pivot-period-from").value || "").slice(0, 10);
      filters.periodTo = ($("pivot-period-to").value || "").slice(0, 10);
      if (filters.periodFrom && filters.periodTo && filters.periodTo < filters.periodFrom) {
        if (id === "pivot-period-from") filters.periodTo = filters.periodFrom;
        else filters.periodFrom = filters.periodTo;
        ensurePivotPeriodRange();
      }
      renderPeriodPivot();
    });
  });

  window.addEventListener("focus", async () => {
    if (blocked || !state) return;
    try {
      const data = await api("/api/reload-excel", { method: "POST" });
      if (data.changed) {
        applyPayload(data);
        renderAll();
        showBanner(t("loadedFromExcel"));
      }
    } catch (_) {}
  });

  async function boot() {
    if (blocked) return;
    applyI18n();
    const data = await api("/api/bootstrap");
    applyPayload(data);
    if (data.setup) $("setup-screen").classList.remove("hidden");
    else showApp();
  }
  boot().catch((err) => {
    $("setup-screen").classList.remove("hidden");
    $("setup-error").textContent = err.message;
  });
})();
