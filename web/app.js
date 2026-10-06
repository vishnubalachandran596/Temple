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

  let state = null;
  let meta = { nakshathras: [], paymentModes: [], frequencies: [] };
  let pivots = null;
  let saveTimer = null;
  let dirty = false;
  const filters = { month: "", pooja: "", expense: "", year: "", yearPooja: "", yearExpense: "" };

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
      activateBody: "Send this device ID. Encode it with your unlock key and this app version, then Base64. That key works only on this computer and this version.",
      deviceId: "Device ID",
      activationKey: "Activation key",
      unlock: "Unlock",
      activateBad: "That key does not match this device.",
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
      income: "Income",
      expenses: "Expenses",
      saved: "Saved",
      saving: "Saving…",
      notSaved: "Not saved",
      needNameNak: "Name and nakshathra are required on every order.",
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
      activateTitle: "Activate",
      activateBody: "Send this device ID. Encode it with your unlock key and this app version, then Base64. That key works only on this computer and this version.",
      deviceId: "Device ID",
      activationKey: "Activation key",
      unlock: "Unlock",
      activateBad: "That key does not match this device.",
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
      needNameNak: "ഓരോ വഴിപാടിനും പേരും നക്ഷത്രവും വേണം.",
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
  function personLabel(s) {
    s = (s || "").trim();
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
    const raw = (row[key] || "").trim();
    if ((typed || "").trim() === personLabel(raw) && !isMlText(raw)) return;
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
  function orderVisible(o) {
    if (!(o.name || "").trim() || !o.nakshathra || !o.date) return true;
    return inPeriod(o.date);
  }
  function expenseVisible(e) {
    if (!e.date || ((e.person || e.remarks) && (!e.itemId || !e.person || !e.remarks))) return true;
    return inPeriod(e.date);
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
  function applyFlow(cash, bank, dFrom, dTo) {
    if (!dFrom || !dTo || dFrom >= dTo) return { cash, bank };
    (state.orders || []).forEach((o) => {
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
  function paintOpening() {
    if (!state) return;
    const cashEl = $("set-cash");
    const bankEl = $("set-bank");
    if (!cashEl || !bankEl) return;
    const { cash, bank } = openingAt(periodFrom());
    cashEl.readOnly = !cashEditable();
    bankEl.readOnly = !bankEditable();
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
        incoming.orders = mergeById(state.orders, incoming.orders);
        incoming.expenses = mergeById(state.expenses, incoming.expenses);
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

  function scheduleSave() {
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

  async function saveNow() {
    if (!state || blocked) return false;
    const err = orderSaveError();
    paintOrderRows();
    if (err) {
      showBanner(err, true);
      setSaveChip("");
      return false;
    }
    try {
      const data = await api("/api/state", {
        method: "PUT",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ state }),
      });
      applyPayload(data);
      dirty = false;
      if (!meta.excelError) showBanner("");
      setSaveChip("saved");
      paintOpening();
      renderMonthPivot();
      renderYearPivot();
      return true;
    } catch (err) {
      showBanner(err.message, true);
      setSaveChip("");
      paintOrderRows();
      return false;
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
      if (!(o.name || "").trim() || !o.nakshathra) return t("needNameNak");
    }
    for (const o of state.orders || []) {
      if (findOrderClash(o)) return t("periodClash");
    }
    return "";
  }

  function paintOrderRows() {
    const bad = {};
    (state.orders || []).forEach((o) => {
      if (!(o.name || "").trim() || !o.nakshathra || findOrderClash(o)) bad[o.id] = true;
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
    const body = $("order-body");
    body.innerHTML = "";
    const opts = (state.poojas || []).map(itemOption);
    (state.orders || []).forEach((o) => {
      if (!orderVisible(o)) return;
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
        if (!orderVisible(row)) renderOrders();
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
      const name = document.createElement("input");
      name.value = personLabel(o.name || "");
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
      const td = (n) => {
        const c = document.createElement("td");
        c.appendChild(n);
        return c;
      };
      tr.append(
        td(date),
        td(poojaCombo),
        td(periodCell(o, pooja)),
        td(amount),
        td(name),
        td(nak),
        td(pay),
        td(ref),
        td(del)
      );
      body.appendChild(tr);
    });
    paintOrderRows();
  }

  function renderExpenses() {
    hideCombo();
    const body = $("expense-body");
    body.innerHTML = "";
    const opts = (state.expenseItems || []).map(itemOption);
    (state.expenses || []).forEach((e) => {
      if (!expenseVisible(e)) return;
      const tr = document.createElement("tr");
      const date = document.createElement("input");
      date.type = "date";
      date.value = e.date || "";
      date.addEventListener("change", () => {
        const row = liveExpense(e.id);
        if (!row) return;
        row.date = date.value;
        scheduleSave();
        if (!expenseVisible(row)) renderExpenses();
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
      });
      const person = document.createElement("input");
      person.value = personLabel(e.person || "");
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
      tr.append(td(date), td(comboEl), td(amount), td(person), td(remarks), td(pay), td(del));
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
    renderMonthPivot();
    renderYearPivot();
  }

  function viewMonths() {
    const keys = new Set();
    const df = periodFrom();
    const dt = periodTo();
    (state.orders || []).forEach((o) => {
      if (inPeriod(o.date)) keys.add(o.date.slice(0, 7));
    });
    (state.expenses || []).forEach((e) => {
      if (inPeriod(e.date)) keys.add(e.date.slice(0, 7));
    });
    if (df) keys.add(df.slice(0, 7));
    return [...keys]
      .filter((k) => k.length === 7 && (!df || k >= df.slice(0, 7)) && (!dt || k <= dt.slice(0, 7)))
      .sort();
  }

  function monthFlowInPeriod(ym) {
    let cashIn = 0;
    let cashOut = 0;
    let bankIn = 0;
    let bankOut = 0;
    let income = 0;
    let expense = 0;
    (state.orders || []).forEach((o) => {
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
    (state.orders || []).forEach((o) => {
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

  function setBoxes(el, box, extraIncome, extraExpense) {
    const income = extraIncome != null ? extraIncome : box.income;
    const expense = extraExpense != null ? extraExpense : box.expense;
    el.innerHTML = `
      <div class="box"><h4>${t("opening")}</h4><div class="n">${money(box.openingTotal)}</div>
        <small>${t("cash")} ${money(box.openingCash)} · ${t("bank")} ${money(box.openingBank)}</small></div>
      <div class="box"><h4>${t("income")}</h4><div class="n">${money(income)}</div></div>
      <div class="box"><h4>${t("expenses")}</h4><div class="n">${money(expense)}</div></div>
      <div class="box green"><h4>${t("closing")}</h4><div class="n">${money(box.closingTotal)}</div>
        <small>${t("cash")} ${money(box.closingCash)} · ${t("bank")} ${money(box.closingBank)}</small></div>`;
  }

  function fillTable(body, rows) {
    body.innerHTML = rows
      .map((r) => `<tr><td>${r[0]}</td><td>${r[1]}</td><td>${money(r[2])}</td></tr>`)
      .join("") || `<tr><td colspan="3" class="muted">${t("noRows")}</td></tr>`;
  }

  function renderMonthPivot() {
    if (!state) return;
    const ym = filters.month;
    const pid = filters.pooja;
    const eid = filters.expense;
    if (!ym) {
      $("month-boxes").innerHTML = "";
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
      if (cnt) {
        incRows.push([displayName(p), cnt, amt]);
        incTotal += amt;
      }
    });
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
      if (cnt) {
        expRows.push([displayName(it), cnt, amt]);
        expTotal += amt;
      }
    });
    setBoxes($("month-boxes"), box, incTotal, expTotal);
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
      if (cnt) {
        incRows.push([displayName(p), cnt, amt]);
        incTotal += amt;
      }
    });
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
      if (cnt) {
        expRows.push([displayName(it), cnt, amt]);
        expTotal += amt;
      }
    });
    setBoxes($("year-boxes"), box, incTotal, expTotal);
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
    renderPoojas();
    renderItems();
    renderOrders();
    renderExpenses();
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
    const today = defaultViewDate();
    state.orders.push({
      id: uid(),
      date: today,
      poojaId: (state.poojas[0] && state.poojas[0].id) || "",
      periodStart: today,
      periodEnd: today,
      amount: state.poojas[0] ? Number(state.poojas[0].price || 0) : 0,
      name: "",
      nakshathra: "",
      paymentMode: "Cash",
      refNumber: "",
      receiptNo: 0,
    });
    scheduleSave();
    renderOrders();
  });
  $("add-expense").addEventListener("click", () => {
    const today = defaultViewDate();
    const it = state.expenseItems[0];
    state.expenses.push({
      id: uid(),
      date: today,
      itemId: it ? it.id : "",
      amount: it && !it.variable ? it.price : 0,
      person: "",
      remarks: "",
      paymentMode: "Cash",
    });
    scheduleSave();
    renderExpenses();
  });

  $("set-cash").addEventListener("change", () => {
    if (!cashEditable()) {
      paintOpening();
      return;
    }
    setPeriodOpeningField("cash", $("set-cash").value);
    scheduleSave();
    paintOpening();
    renderPivots();
  });
  $("set-bank").addEventListener("change", () => {
    if (!bankEditable()) {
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

  $("btn-export").addEventListener("click", async () => {
    try {
      const res = await fetch("/api/export");
      if (!res.ok) throw new Error("Export failed");
      const blob = await res.blob();
      const dispo = res.headers.get("Content-Disposition") || "";
      const m = dispo.match(/filename="([^"]+)"/);
      const a = document.createElement("a");
      a.href = URL.createObjectURL(blob);
      a.download = m ? m[1] : "Temple_Export.xlsx";
      a.click();
      URL.revokeObjectURL(a.href);
      showBanner(t("exported"));
    } catch (err) {
      showBanner(err.message, true);
    }
  });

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

  $("pivot-monthly").addEventListener("click", () => {
    $("pivot-monthly").classList.add("primary");
    $("pivot-yearly").classList.remove("primary");
    $("pivot-month-view").classList.remove("hidden");
    $("pivot-year-view").classList.add("hidden");
  });
  $("pivot-yearly").addEventListener("click", () => {
    $("pivot-yearly").classList.add("primary");
    $("pivot-monthly").classList.remove("primary");
    $("pivot-year-view").classList.remove("hidden");
    $("pivot-month-view").classList.add("hidden");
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

  async function showActivateScreen() {
    $("app").classList.add("hidden");
    $("setup-screen").classList.add("hidden");
    $("activate-screen").classList.remove("hidden");
    try {
      const data = await fetch("/api/bootstrap").then((r) => r.json());
      $("device-id").textContent = data.deviceId || "";
      showVersion(data.version || "");
    } catch (_) {}
  }
  async function boot() {
    if (blocked) return;
    applyI18n();
    const data = await api("/api/bootstrap");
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
  $("activate-key").addEventListener("keydown", (ev) => {
    if (ev.key === "Enter") {
      ev.preventDefault();
      submitActivate();
    }
  });
  boot().catch((err) => {
    $("activate-screen").classList.remove("hidden");
    $("activate-error").textContent = err.message;
  });
})();
