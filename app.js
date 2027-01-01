```javascript
import { createClient } from "https://esm.sh/@supabase/supabase-js@2";

// Supabase Configuration
const SUPABASE_URL = "https://muhxfvjoyzupavssnneq.supabase.co";
const SUPABASE_PUBLISHABLE_KEY = "sb_publishable_w2Yrap7vAAOQS9Sh03rExQ_jt6Anvjk";

const TABLE = "ruby_price_list";
const BUCKET = "price_files";
const PAGE_SIZE = 40;

const $ = id => document.getElementById(id);

const supabase = createClient(
  SUPABASE_URL,
  SUPABASE_PUBLISHABLE_KEY
);

let products = [];
let filtered = [];
let visible = PAGE_SIZE;
let isAdmin = false;


// ------------------------------
// MESSAGE
// ------------------------------

function say(text, error = false) {
  $("message").textContent = text;
  $("message").classList.toggle("error", error);
}


// ------------------------------
// PRICE FORMAT
// ------------------------------

function money(value) {
  if (value === null || value === undefined || value === "") {
    return "—";
  }

  return "₹" + Number(value).toLocaleString("en-IN", {
    maximumFractionDigits: 2
  });
}

function num(value) {
  if (
    value === null ||
    value === undefined ||
    String(value).trim() === ""
  ) {
    return null;
  }

  const n = Number(
    String(value)
      .replace(/,/g, "")
      .replace(/[₹$]/g, "")
      .trim()
  );

  return Number.isFinite(n) ? n : null;
}


// ------------------------------
// EXCEL COLUMN FINDER
// ------------------------------

function column(headers, name) {
  return headers.findIndex(
    value =>
      String(value).trim().toLowerCase() ===
      name.toLowerCase()
  );
}


// ------------------------------
// EXCEL PARSER
// ------------------------------

async function parseExcel(file) {

  if (!window.XLSX) {
    throw Error(
      "Excel reader library did not load. Check internet and reload."
    );
  }

  const workbook = XLSX.read(
    new Uint8Array(await file.arrayBuffer()),
    { type: "array" }
  );

  if (!workbook.SheetNames.length) {
    throw Error("No worksheet found in Excel.");
  }

  const rows = XLSX.utils.sheet_to_json(
    workbook.Sheets[workbook.SheetNames[0]],
    {
      header: 1,
      defval: "",
      raw: false
    }
  );

  if (rows.length < 2) {
    throw Error("No product rows found.");
  }

  const headers = rows[0].map(value =>
    String(value).trim()
  );

  const indexes = {
    code: column(headers, "Code"),
    name: column(headers, "Name"),
    with_tax: column(headers, "With Tax"),
    sales_rate_a: column(headers, "Sales Rate A"),
    sales_rate_b: column(headers, "Sales Rate B"),
    sales_rate_c: column(headers, "Sales Rate C")
  };

  if (Object.values(indexes).some(value => value < 0)) {
    throw Error(
      "Required Excel columns missing. Check the six column headings."
    );
  }

  const result = rows.slice(1).map(row => ({
    code: String(row[indexes.code] ?? "").trim(),
    name: String(row[indexes.name] ?? "").trim(),
    with_tax: num(row[indexes.with_tax]),
    sales_rate_a: num(row[indexes.sales_rate_a]),
    sales_rate_b: num(row[indexes.sales_rate_b]),
    sales_rate_c: num(row[indexes.sales_rate_c])
  })).filter(product => product.code || product.name);

  if (!result.length) {
    throw Error("No valid products found.");
  }

  return result;
}


// ------------------------------
// PRODUCT CARD
// ------------------------------

function makeCard(product) {

  const el = document.createElement("article");
  el.className = "card";

  const code = document.createElement("div");
  code.className = "code";
  code.textContent = "Product Code: " + (product.code || "—");

  const name = document.createElement("div");
  name.className = "name";
  name.textContent = product.name || "Unnamed product";

  const prices = document.createElement("div");
  prices.className = "prices";

  const tax = document.createElement("div");

  const taxLabel = document.createElement("small");
  taxLabel.textContent = "With Tax";

  const taxValue = document.createElement("strong");
  taxValue.textContent = money(product.with_tax);

  tax.append(taxLabel, taxValue);

  const rate = document.createElement("div");
  rate.className = "rate";

  const select = document.createElement("select");
  select.setAttribute("aria-label", "Choose sales rate");

  const rateOptions = [
    ["sales_rate_a", "Sales Rate A"],
    ["sales_rate_b", "Sales Rate B"],
    ["sales_rate_c", "Sales Rate C"]
  ];

  rateOptions.forEach(([value, label]) => {
    const option = document.createElement("option");
    option.value = value;
    option.textContent = label;
    select.append(option);
  });

  const sale = document.createElement("div");
  sale.className = "sale";
  sale.textContent = money(product.sales_rate_a);

  select.onchange = () => {
    sale.textContent = money(product[select.value]);
  };

  rate.append(select, sale);
  prices.append(tax, rate);
  el.append(code, name, prices);

  return el;
}


// ------------------------------
// SEARCH
// ------------------------------

function renderSearch(query = "") {

  const target = $("searchResults");
  target.replaceChildren();

  query = query.trim().toLowerCase();

  if (!products.length) {
    target.innerHTML =
      '<div class="empty">No shared price list yet. Upload the first Excel file.</div>';
    return;
  }

  if (!query) {
    $("searchHint").textContent = "Start typing to search.";
    return;
  }

  const matches = products.filter(product =>
    String(product.code).toLowerCase().includes(query) ||
    String(product.name).toLowerCase().includes(query)
  ).slice(0, 80);

  $("searchHint").textContent =
    matches.length + " matching product(s)";

  if (!matches.length) {
    target.innerHTML =
      '<div class="empty">No matching products found.</div>';
    return;
  }

  matches.forEach(product => {
    target.append(makeCard(product));
  });
}


// ------------------------------
// ALL PRODUCTS
// ------------------------------

function renderAll(reset = true) {

  if (reset) {
    visible = PAGE_SIZE;
  }

  const query = $("allSearchInput").value
    .trim()
    .toLowerCase();

  filtered = query
    ? products.filter(product =>
        String(product.code).toLowerCase().includes(query) ||
        String(product.name).toLowerCase().includes(query)
      )
    : products;

  const target = $("allResults");
  target.replaceChildren();

  filtered.slice(0, visible).forEach(product => {
    target.append(makeCard(product));
  });

  $("loadMoreBtn").hidden = visible >= filtered.length;

  if (!filtered.length) {
    target.innerHTML =
      '<div class="empty">No products found.</div>';
  }
}


// ------------------------------
// PRODUCT SUMMARY
// ------------------------------

function summary(meta) {

  $("productCount").textContent =
    products.length.toLocaleString("en-IN") + " products";

  if (meta) {

    $("fileStatus").textContent =
      "Latest file: " +
      meta.filename +
      " · Updated: " +
      new Date(meta.updated_at).toLocaleString();

  } else {

    $("fileStatus").textContent =
      "No shared price list uploaded yet";

  }
}


// ------------------------------
// LOAD PRODUCTS FROM DATABASE
// ------------------------------

async function loadProducts() {

  try {

    const { data, error } = await supabase
      .from(TABLE)
      .select("id,filename,products,updated_at,storage_path")
      .eq("id", 1)
      .maybeSingle();

    if (error) {
      throw error;
    }

    products =
      data && Array.isArray(data.products)
        ? data.products
        : [];

    summary(data);
    renderSearch($("searchInput").value);
    renderAll();

    $("connectionStatus").textContent =
      "Connected to Supabase";

  } catch (error) {

    $("connectionStatus").textContent =
      "Connection problem";

    say(
      "Could not load products: " + error.message,
      true
    );
  }
}


// ------------------------------
// ADMIN AUTHENTICATION
// ------------------------------

function updateAdminButtons() {
  $("loginBtn").hidden = isAdmin;
  $("logoutBtn").hidden = !isAdmin;
  $("uploadBtn").hidden = !isAdmin;
}


async function checkAdminAccess(session) {

  isAdmin = false;

  if (session?.user) {

    const { data, error } = await supabase
      .from("admin_users")
      .select("user_id")
      .eq("user_id", session.user.id)
      .maybeSingle();

    if (error) {
      console.error("Admin verification failed:", error);
    } else {
      isAdmin = Boolean(data);
    }
  }

  updateAdminButtons();

  return isAdmin;
}


async function handleAdminLogin() {

  const email = $("adminEmail").value.trim();
  const password = $("adminPassword").value;

  if (!email || !password) {
    $("loginMessage").textContent =
      "Enter your email and password.";
    return;
  }

  $("confirmLoginBtn").disabled = true;
  $("loginMessage").textContent = "Checking login…";

  try {

    const { data, error } = await supabase.auth.signInWithPassword({
      email,
      password
    });

    if (error) throw error;

    const allowed = await checkAdminAccess(data.session);

    if (!allowed) {
      await supabase.auth.signOut();
      throw Error("This account is not authorised as an admin.");
    }

    $("loginDialog").close();
    $("adminPassword").value = "";
    $("loginMessage").textContent = "";

    say("Admin login successful. Excel upload is now available.");

  } catch (error) {

    $("loginMessage").textContent = error.message;

  } finally {

    $("confirmLoginBtn").disabled = false;

  }
}


async function handleAdminLogout() {

  const { error } = await supabase.auth.signOut();

  if (error) {
    say("Logout failed: " + error.message, true);
    return;
  }

  isAdmin = false;
  updateAdminButtons();

  say("Logged out. Public search is still available.");
}


// ------------------------------
// UPLOAD EXCEL
// ------------------------------

async function uploadExcel(file) {

  if (!isAdmin) {
    throw Error("Admin login is required to upload Excel.");
  }

  if (!file) {
    throw Error("Choose an Excel file.");
  }

  const ext = file.name.toLowerCase().split(".").pop();

  if (!["xls", "xlsx"].includes(ext)) {
    throw Error("Only .xls and .xlsx files are supported.");
  }

  $("confirmUploadBtn").disabled = true;
  $("uploadBtn").disabled = true;

  try {

    say("Step 1/3: Reading Excel file…");

    const parsed = await parseExcel(file);

    say(
      `Step 2/3: ${parsed.length} products read. Uploading original Excel…`
    );

    const path = `current/Ruby_price_list.${ext}`;

    const mime = ext === "xls"
      ? "application/vnd.ms-excel"
      : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

    const { error: storageError } = await supabase
      .storage
      .from(BUCKET)
      .upload(path, file, {
        upsert: true,
        contentType: mime
      });

    if (storageError) {
      throw Error(
        "Storage upload failed: " + storageError.message
      );
    }

    say("Step 3/3: Saving six product fields to Database…");

    const { error: dbError } = await supabase
      .from(TABLE)
      .upsert({
        id: 1,
        filename: file.name,
        storage_path: path,
        products: parsed,
        updated_at: new Date().toISOString()
      }, {
        onConflict: "id"
      });

    if (dbError) {
      throw Error(
        "Database update failed: " + dbError.message
      );
    }

    products = parsed;

    summary({
      filename: file.name,
      updated_at: new Date().toISOString()
    });

    renderSearch("");
    renderAll();

    $("uploadDialog").close();
    $("fileInput").value = "";
    $("selectedFileName").textContent = "No file selected";

    say(
      `Success! ${products.length.toLocaleString("en-IN")} products uploaded successfully.`
    );

  } finally {

    $("confirmUploadBtn").disabled =
      !$("fileInput").files.length;

    $("uploadBtn").disabled = false;

  }
}


// ------------------------------
// WEBSITE EVENTS
// ------------------------------

function setup() {

  updateAdminButtons();

  $("loginBtn").onclick = () => {
    $("loginMessage").textContent = "";
    $("adminEmail").value = "";
    $("adminPassword").value = "";
    $("loginDialog").showModal();
  };

  $("cancelLoginBtn").onclick = () => {
    $("loginDialog").close();
  };

  $("confirmLoginBtn").onclick = handleAdminLogin;

  $("logoutBtn").onclick = handleAdminLogout;

  $("loginDialog").addEventListener("close", () => {
    $("adminPassword").value = "";
  });

  $("uploadBtn").onclick = () => {
    $("uploadDialog").showModal();
  };

  $("cancelUploadBtn").onclick = () => {
    $("uploadDialog").close();
  };

  $("fileInput").onchange = event => {

    const file = event.target.files[0];

    $("selectedFileName").textContent =
      file ? file.name : "No file selected";

    $("confirmUploadBtn").disabled = !file;

  };

  $("confirmUploadBtn").onclick = async () => {

    try {

      await uploadExcel(
        $("fileInput").files[0]
      );

    } catch (error) {

      say(error.message, true);

    } finally {

      $("confirmUploadBtn").disabled =
        !$("fileInput").files.length;

      $("uploadBtn").disabled = false;

    }
  };

  $("refreshBtn").onclick = loadProducts;

  $("searchInput").oninput = event => {
    renderSearch(event.target.value);
  };

  $("clearSearchBtn").onclick = () => {
    $("searchInput").value = "";
    renderSearch("");
  };

  $("allSearchInput").oninput = () => {
    renderAll();
  };

  $("loadMoreBtn").onclick = () => {
    visible += PAGE_SIZE;
    renderAll(false);
  };

  document.querySelectorAll(".tab").forEach(tab => {

    tab.onclick = () => {

      document.querySelectorAll(".tab").forEach(item => {
        item.classList.toggle("active", item === tab);
      });

      document.querySelectorAll(".page").forEach(page => {
        page.classList.toggle(
          "active",
          page.id === tab.dataset.page
        );
      });

      if (tab.dataset.page === "allPage") {
        renderAll();
      }
    };
  });
}


// ------------------------------
// INITIALIZE
// ------------------------------

async function init() {

  setup();

  if (
    SUPABASE_URL.startsWith("PASTE_") ||
    SUPABASE_PUBLISHABLE_KEY.startsWith("PASTE_") ||
    SUPABASE_PUBLISHABLE_KEY === "YOUR_EXISTING_PUBLISHABLE_KEY"
  ) {

    $("connectionStatus").textContent = "Setup required";

    say(
      "Add your Supabase Publishable Key in app.js.",
      true
    );

    return;
  }

  const { data: sessionData } = await supabase.auth.getSession();

  await checkAdminAccess(sessionData.session);

  supabase.auth.onAuthStateChange((_event, session) => {
    setTimeout(() => {
      checkAdminAccess(session);
    }, 0);
  });

  await loadProducts();
}

init();
```
