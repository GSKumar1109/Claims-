// ===== Config =====
const NUM_PRODUCTS = 8;
const STORAGE_KEY = "depotSalesManager.v2"; // bump version for new structure

// ✅ Fixed product names (always 8)
const FIXED_PRODUCTS = [
  "MC VSOP",
  "MCB",
  "SSW",
  "KWB",
  "DSPG",
  "MC RUM",
  "GSW",
  "GSB",
];
// ✅ Fixed list of depots in exact order
const DEPOTS = [
  "KNL",
  "NDYL",
  "ATP-I",
  "ATP-II",
  "CTR-I",
  "CTR-II",
  "CTR-III",
  "CDP",
  "PDTR",
  "NLR-I",
  "NLR-II",
  "PKM-I",
  "PKM-II",
  "VZA-I",
  "VZA-II",
  "VZA-III",
  "GNT-I",
  "GNT-II",
  "GNT-III",
  "EG-I",
  "EG-II",
  "EG-III",
  "WG-I",
  "WG-II",
  "WG-III",
  "VSKP-I",
  "VSKP-II",
  "VSKP-III",
  "VZM",
  "SKLM",
];

// ===== State =====
const state = {
  products: [...FIXED_PRODUCTS], // 👈 use fixed names directly
  data: {},
  get currentDepot() {
    return document.getElementById("depotSelect").value;
  },
};

// ===== Utilities =====
const fmt = new Intl.NumberFormat(undefined, { maximumFractionDigits: 0 });
const money = (v) => fmt.format(Math.round(v || 0));
const toNum = (v) => {
  const n = parseFloat(v);
  return Number.isFinite(n) ? n : 0;
};
const uid = () => Math.random().toString(36).slice(2, 9);

function productsTotal(arr) {
  return (arr || []).reduce((s, p) => s + toNum(p.cases) * toNum(p.rate), 0);
}

function getCurrentKey() {
  const depot = state.currentDepot;
  const year = document.getElementById("yearSelect").value;
  const month = document.getElementById("monthSelect").value;
  return { depot, year, month };
}

// ===== Product Name Handling =====
let productCount = NUM_PRODUCTS;
let productNames = [...state.products];

function renderProductNames() {
  const grid = document.getElementById("productNameGrid");
  grid.innerHTML = "";
  productNames.forEach((name, i) => {
    const input = document.createElement("input");
    input.value = name;
    input.dataset.index = i;
    input.addEventListener("input", (e) => {
      productNames[i] = e.target.value;
      state.products = [...productNames];
      renderProductInputs();
      render();
    });
    grid.appendChild(input);
  });
}

// ===== Excel Export =====
document
  .getElementById("exportExcelBtn")
  .addEventListener("click", function () {
    const { depot, year, month } = getCurrentKey();

    if (!depot) {
      alert("Please select a depot first.");
      return;
    }
    const table = document.getElementById("dataTable");
    if (!table || table.rows.length === 0) {
      alert("No data found in the table for this depot/month/year.");
      return;
    }

    const tableClone = table.cloneNode(true);
    for (let row of tableClone.rows) {
      const lastCell = row.cells[row.cells.length - 1];
      if (lastCell && lastCell.innerText.trim().toLowerCase() === "delete") {
        row.deleteCell(row.cells.length - 1);
      }
    }

    const ws = XLSX.utils.table_to_sheet(tableClone);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, depot);

    XLSX.writeFile(wb, `${depot}_${month}_${year}.xlsx`);
  });

// ===== Product Inputs =====
function renderProductInputs() {
  const container = document.getElementById("productInputs");
  container.innerHTML = "";
  productNames.forEach((name, i) => {
    const tpl = document
      .getElementById("productInputTpl")
      .content.cloneNode(true);
    tpl.querySelector("[data-role=label]").textContent = name;
    container.appendChild(tpl);
  });
}

document.getElementById("addProduct").addEventListener("click", () => {
  productCount++;
  productNames.push(`P${productCount}`);
  state.products = [...productNames];
  renderProductNames();
  renderProductInputs();
  render();
});

document.getElementById("removeProduct").addEventListener("click", () => {
  if (productCount > 1) {
    productCount--;
    productNames.pop();
    state.products = [...productNames];
    renderProductNames();
    renderProductInputs();
    render();
  } else {
    alert("At least one product must remain!");
  }
});

// ===== Storage =====
function load() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed.products) {
        state.products = [...FIXED_PRODUCTS];
        productNames = [...FIXED_PRODUCTS];
        productCount = FIXED_PRODUCTS.length;
      }
      if (parsed.data) {
        state.data = parsed.data; // keep nested structure
      }
    }
  } catch (e) {
    console.warn("Load failed", e);
  }
}
function save() {
  localStorage.setItem(
    STORAGE_KEY,
    JSON.stringify({ products: state.products, data: state.data })
  );
}

// ===== Init Depot Select =====
function initDepotSelect() {
  const sel = document.getElementById("depotSelect");
  sel.innerHTML = "";
  DEPOTS.forEach((dep) => {
    const opt = document.createElement("option");
    opt.value = dep;
    opt.textContent = dep;
    sel.appendChild(opt);
  });
  const last = localStorage.getItem(STORAGE_KEY + ":lastDepot");
  if (last && DEPOTS.includes(last)) sel.value = last;
  else sel.value = DEPOTS[0];
  sel.addEventListener("change", () => {
    localStorage.setItem(STORAGE_KEY + ":lastDepot", sel.value);
    render();
  });
}

function initMonthYear() {
  const yearSel = document.getElementById("yearSelect");
  const monthSel = document.getElementById("monthSelect");
  const now = new Date();
  const thisYear = now.getFullYear();

  yearSel.innerHTML = "";
  for (let y = thisYear - 5; y <= thisYear + 2; y++) {
    const opt = document.createElement("option");
    opt.value = y;
    opt.textContent = y;
    yearSel.appendChild(opt);
  }

  const savedMonth = localStorage.getItem("selectedMonth");
  const savedYear = localStorage.getItem("selectedYear");

  if (savedMonth) {
    monthSel.value = savedMonth;
  } else {
    monthSel.value = String(now.getMonth() + 1).padStart(2, "0");
  }

  if (savedYear) {
    yearSel.value = savedYear;
  } else {
    yearSel.value = thisYear;
  }

  monthSel.addEventListener("change", () => {
    localStorage.setItem("selectedMonth", monthSel.value);
    render();
  });
  yearSel.addEventListener("change", () => {
    localStorage.setItem("selectedYear", yearSel.value);
    render();
  });
}

// ===== Product Names =====
function initProductNames() {
  renderProductNames();
  document.getElementById("saveNames").onclick = () => {
    const inputs = [...document.querySelectorAll("#productNameGrid input")];
    productNames = inputs.map(
      (i, idx) => i.value.trim() || `Product ${idx + 1}`
    );
    state.products = [...productNames];
    save();
    renderProductInputs();
    render();
  };
  document.getElementById("resetNames").onclick = () => {
    state.products = Array.from(
      { length: productCount },
      (_, i) => `Product ${i + 1}`
    );
    productNames = [...state.products];
    save();
    initProductNames();
    renderProductInputs();
    render();
  };
}

// ===== Form =====
function buildFormProducts() {
  const wrap = document.getElementById("productInputs");
  wrap.innerHTML = "";
  for (let i = 0; i < productCount; i++) {
    const tpl = document.getElementById("productInputTpl");
    const node = tpl.content.firstElementChild.cloneNode(true);
    node.querySelector("[data-role=label]").textContent = state.products[i];
    const cases = node.querySelector("[data-role=cases]");
    const rate = node.querySelector("[data-role=rate]");
    const amount = node.querySelector("[data-role=amount]");
    function recalc() {
      amount.value = (toNum(cases.value) * toNum(rate.value)).toFixed(2);
      totalFromForm();
    }
    cases.addEventListener("input", recalc);
    rate.addEventListener("input", recalc);
    wrap.appendChild(node);
  }
}

function totalFromForm() {
  const productRows = document.querySelectorAll("#productInputs .product-row");
  let sumCases = 0,
    sumAmount = 0;

  productRows.forEach((row) => {
    const casesInput = row.querySelector("[data-role=cases]");
    const rateInput = row.querySelector("[data-role=rate]");
    const amountInput = row.querySelector("[data-role=amount]");

    const cases = toNum(casesInput.value);
    const rate = toNum(rateInput.value);
    const amount = cases * rate;

    amountInput.value = money(amount);

    sumCases += cases;
    sumAmount += amount;
  });

  const perCase = sumCases > 0 ? sumAmount / sumCases : 0;
  document.getElementById(
    "formTotal"
  ).textContent = `Row Total → Cases: ${money(sumCases)} | Per Case: ${money(
    perCase
  )} | Amount: ${money(sumAmount)}`;

  return { cases: sumCases, amount: sumAmount, perCase };
}

function initForm() {
  buildFormProducts();
  const form = document.getElementById("entryForm");
  form.addEventListener("submit", (e) => {
    e.preventDefault();
    const syndicate = document.getElementById("syndicate").value.trim();
    const chequeFavour = document.getElementById("chequeInFavour").value.trim();
    const shopIds = document
      .getElementById("shopIds")
      .value.split(",")
      .map((s) => s.trim())
      .filter(Boolean);
    if (!syndicate || shopIds.length === 0)
      return alert("Enter Syndicate and at least one Shop ID");

    const products = [...document.querySelectorAll("#productInputs .card")].map(
      (card) => {
        const cases = toNum(card.querySelector("[data-role=cases]").value);
        const rate = toNum(card.querySelector("[data-role=rate]").value);
        const amount = cases * rate;
        const perCase = cases > 0 ? amount / cases : 0;
        return { cases, rate, amount, perCase };
      }
    );

    const totals = products.reduce(
      (acc, p) => {
        acc.cases += p.cases;
        acc.amount += p.amount;
        return acc;
      },
      { cases: 0, amount: 0 }
    );
    totals.perCase = totals.cases > 0 ? totals.amount / totals.cases : 0;

    const { depot, year, month } = getCurrentKey();
    if (!state.data[depot]) state.data[depot] = {};
    if (!state.data[depot][year]) state.data[depot][year] = {};
    if (!state.data[depot][year][month]) state.data[depot][year][month] = [];

    const existing = state.data[depot][year][month].find(
      (r) => r.syndicate === syndicate
    );
    if (existing) {
      existing.shopIds = [...new Set([...existing.shopIds, ...shopIds])];
      existing.products = products;
      existing.totals = totals;
      existing.chequeFavour = chequeFavour; // ✅ store cheque nameS
    }  else {
  state.data[depot][year][month].push({
    id: uid(),
    syndicate,
    shopIds,
    products,
    totals,
    chequeFavour: chequeFavour  // ✅ store actual input
  });
}


    save();
    form.reset();
    buildFormProducts();
    totalFromForm();
    render();
  });
  document.getElementById("clearForm").onclick = () => {
    form.reset();
    buildFormProducts();
    totalFromForm();
  };
}

// ===== Rendering =====
function render() {
  const { depot, year, month } = getCurrentKey();
  const rows = (state.data[depot]?.[year]?.[month] || []).slice();
  document.getElementById("rowCount").textContent = `${rows.length} rows`;
  const tbl = document.getElementById("dataTable");
  tbl.innerHTML = "";

  // headers
  const thead = document.createElement("thead");
  const totalCols = 2 + productCount * 3 + 3 + 1 + 1; // +1 for Cheque

  // Heading row 1
  const trCompany = document.createElement("tr");
  const thCompany = document.createElement("th");
  thCompany.colSpan = totalCols;
  thCompany.textContent = "SRIVEN ENTERPRISES";
  thCompany.style.textAlign = "center";
  thCompany.style.fontSize = "20px";
  thCompany.style.fontWeight = "bold";
  thCompany.style.background = "#e0e0e0";
  trCompany.appendChild(thCompany);
  thead.appendChild(trCompany);

  // Heading row 2
  const trTitle = document.createElement("tr");
  const thTitle = document.createElement("th");
  thTitle.colSpan = totalCols;
  const monthName = new Date(`${year}-${month}-01`).toLocaleString("default", {
    month: "long",
  });
  thTitle.textContent = `Claim Report From — ${depot} for ${monthName} ${year}`;
  thTitle.style.textAlign = "center";
  thTitle.style.fontSize = "16px";
  thTitle.style.background = "#f0f0f0";
  trTitle.appendChild(thTitle);
  thead.appendChild(trTitle);

  // column headers
  const tr1 = document.createElement("tr");
  tr1.appendChild(
    Object.assign(document.createElement("th"), { textContent: "Syndicate" })
  );
  tr1.appendChild(
    Object.assign(document.createElement("th"), { textContent: "Shop IDs" })
  );
  for (let i = 0; i < productCount; i++) {
    const th = document.createElement("th");
    th.colSpan = 3;
    th.textContent = state.products[i];
    tr1.appendChild(th);
  }
  const thRow = document.createElement("th");
  thRow.colSpan = 3;
  thRow.textContent = "Row Totals";
  tr1.appendChild(thRow);

  // ✅ NEW Cheque column
tr1.appendChild(
  Object.assign(document.createElement("th"), { textContent: "Cheque in favour" })
);

  tr1.appendChild(
    Object.assign(document.createElement("th"), { textContent: "Action" })
  );
  thead.appendChild(tr1);


  const tr2 = document.createElement("tr");
  tr2.appendChild(document.createElement("th"));
  tr2.appendChild(document.createElement("th"));
  for (let i = 0; i < productCount; i++) {
    tr2.appendChild(
      Object.assign(document.createElement("th"), { textContent: "Cases" })
    );
    tr2.appendChild(
      Object.assign(document.createElement("th"), { textContent: "Rate" })
    );
    tr2.appendChild(
      Object.assign(document.createElement("th"), { textContent: "Amount" })
    );
  }
  tr2.appendChild(
    Object.assign(document.createElement("th"), { textContent: "Cases" })
  );
  tr2.appendChild(
    Object.assign(document.createElement("th"), { textContent: "Per Case" })
  );
  tr2.appendChild(
    Object.assign(document.createElement("th"), { textContent: "Amount" })
  );

  // ✅ blank under Cheque column
tr2.appendChild(document.createElement("th"));

  tr2.appendChild(
    Object.assign(document.createElement("th"), { textContent: "Delete" })
  );
  thead.appendChild(tr2);

  tbl.appendChild(thead);

  const tbody = document.createElement("tbody");
  const depotCases = Array(productCount).fill(0);
  const depotAmounts = Array(productCount).fill(0);
  let depotCasesTotal = 0,
    depotAmountTotal = 0;

  for (const r of rows) {
    const tr = document.createElement("tr");
    tr.appendChild(
      Object.assign(document.createElement("td"), { textContent: r.syndicate })
    );
    tr.appendChild(
      Object.assign(document.createElement("td"), {
        textContent: (r.shopIds || []).join(", "),
      })
    );


    let rowCases = 0,
      rowAmount = 0;

    r.products.forEach((p, i) => {
      const cases = toNum(p.cases);
      const rate = toNum(p.rate);
      const amount = cases * rate;

      depotCases[i] += cases;
      depotAmounts[i] += amount;
      rowCases += cases;
      rowAmount += amount;

      tr.appendChild(
        Object.assign(document.createElement("td"), {
          textContent: money(cases),
        })
      );
      tr.appendChild(
        Object.assign(document.createElement("td"), {
          textContent: money(rate),
        })
      );
      tr.appendChild(
        Object.assign(document.createElement("td"), {
          textContent: money(amount),
        })
      );
    });

    const rowPerCase = rowCases > 0 ? rowAmount / rowCases : 0;
    depotCasesTotal += rowCases;
    depotAmountTotal += rowAmount;

    tr.appendChild(
      Object.assign(document.createElement("td"), {
        innerHTML: `<b>${money(rowCases)}</b>`,
      })
    );
    tr.appendChild(
      Object.assign(document.createElement("td"), {
        innerHTML: `<b>${money(rowPerCase)}</b>`,
      })
    );
    tr.appendChild(
      Object.assign(document.createElement("td"), {
        innerHTML: `<b>${money(rowAmount)}</b>`,
      })
    );

      tr.appendChild(
  Object.assign(document.createElement("td"), {
    textContent: r.chequeFavour || ""
  })
);

    const tdDelete = document.createElement("td");
    const btn = document.createElement("button");
    btn.textContent = "Delete";
    btn.className = "btn-danger";
    btn.onclick = () => {
      state.data[depot][year][month] = state.data[depot][year][month].filter(
        (x) => x.id !== r.id
      );
      save();
      render();
    };
    tdDelete.appendChild(btn);
    tr.appendChild(tdDelete);

    tbody.appendChild(tr);
  }
  tbl.appendChild(tbody);

  const tfoot = document.createElement("tfoot");
  const trF = document.createElement("tr");
  trF.appendChild(
    Object.assign(document.createElement("td"), { textContent: "Depot Total" })
  );
  trF.appendChild(document.createElement("td"));

  depotCases.forEach((cases, i) => {
    const amount = depotAmounts[i];
    const rate = cases > 0 ? amount / cases : 0;
    trF.appendChild(
      Object.assign(document.createElement("td"), {
        innerHTML: `<b>${money(cases)}</b>`,
      })
    );
    trF.appendChild(
      Object.assign(document.createElement("td"), {
        innerHTML: `<b>${money(rate)}</b>`,
      })
    );
    trF.appendChild(
      Object.assign(document.createElement("td"), {
        innerHTML: `<b>${money(amount)}</b>`,
      })
    );
  });

  const depotPerCase =
    depotCasesTotal > 0 ? depotAmountTotal / depotCasesTotal : 0;
  trF.appendChild(
    Object.assign(document.createElement("td"), {
      innerHTML: `<b>${money(depotCasesTotal)}</b>`,
    })
  );
  trF.appendChild(
    Object.assign(document.createElement("td"), {
      innerHTML: `<b>${money(depotPerCase)}</b>`,
    })
  );
  trF.appendChild(
    Object.assign(document.createElement("td"), {
      innerHTML: `<b>${money(depotAmountTotal)}</b>`,
    })
  );

  trF.appendChild(document.createElement("td")); // empty cell under Cheque column

  tfoot.appendChild(trF);
  tbl.appendChild(tfoot);
}

// ===== Export / Import / Clear =====
function initIO() {
  document.getElementById("clearDepot").onclick = () => {
    const { depot, year, month } = getCurrentKey();
    if (confirm(`Clear all data for ${depot} — ${month}/${year}?`)) {
      if (state.data[depot]?.[year]?.[month]) {
        state.data[depot][year][month] = []; // ✅ clear only that month/year
        save();
        render();
      } else {
        alert("No data found for this depot/month/year.");
      }
    }
  };
}


// ===== Boot =====
load();
initDepotSelect();
initMonthYear(); // ✅ month/year first
initProductNames();
initForm();
initIO();
totalFromForm();
render();
