// =========================================================================
// DNLOOP BACKEND — GOOGLE SHEETS + GOOGLE APPS SCRIPT
// Tempelkan seluruh kode ini ke Extensions > Apps Script pada Google Sheet Anda.
// =========================================================================

const SHEET_PRODUCTS = "Products";
const SHEET_SETTINGS = "Settings";
const SHEET_ORDERS = "Orders";

// Ganti token rahasia ini dengan password/token admin pilihan Anda sendiri
const SECRET_TOKEN = "DNLOOP_ADMIN_SECRET_2026";

function getDb() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let prodSheet = ss.getSheetByName(SHEET_PRODUCTS);
  if (!prodSheet) {
    prodSheet = ss.insertSheet(SHEET_PRODUCTS);
    prodSheet.appendRow(["id", "name", "desc", "category", "price", "stock", "image", "visible", "addons_json", "updated_at"]);
    const now = new Date().toISOString();
    prodSheet.appendRow(["pink", "PINK KNIT BALACLAVA", "Ribbed knit full-face balaclava. Soft pink color.", "BALACLAVA", 0, 10, "assets/pink-knit.jpeg", true, "[]", now]);
    prodSheet.appendRow(["horned", "HORNED CUSTOM BALACLAVA", "Blue crochet balaclava with playful two-tone horns.", "CUSTOM", 0, 10, "assets/blue-horned.jpeg", true, "[]", now]);
  }

  let setSheet = ss.getSheetByName(SHEET_SETTINGS);
  if (!setSheet) {
    setSheet = ss.insertSheet(SHEET_SETTINGS);
    setSheet.appendRow(["key", "value"]);
    const defaults = [
      ["bannerText", "INDEPENDENT KNITWEAR · MADE TO STAND OUT"],
      ["announcement", ""],
      ["preorderOpen", "true"],
      ["preorderNote", "PRE-ORDER OPEN"],
      ["instagram", ""],
      ["whatsapp", ""]
    ];
    defaults.forEach(r => setSheet.appendRow(r));
  }

  let ordSheet = ss.getSheetByName(SHEET_ORDERS);
  if (!ordSheet) {
    ordSheet = ss.insertSheet(SHEET_ORDERS);
    ordSheet.appendRow(["doc_id", "order_code", "customer_name", "whatsapp", "instagram", "notes", "reference_data", "items_json", "total_price", "status", "created_at"]);
  }

  return { ss, prodSheet, setSheet, ordSheet };
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function readProducts(prodSheet) {
  const values = prodSheet.getDataRange().getValues();
  if (values.length <= 1) return [];
  const out = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[0]) continue;
    let addons = [];
    try { addons = JSON.parse(r[8] || "[]"); } catch (e) { addons = []; }
    out.push({
      id: String(r[0]),
      name: String(r[1] || ""),
      desc: String(r[2] || ""),
      category: String(r[3] || "KNITWEAR"),
      price: Number(r[4] || 0),
      stock: Number(r[5] ?? 0),
      image: String(r[6] || "assets/pink-knit.jpeg"),
      visible: String(r[7]).toLowerCase() !== "false",
      addons: Array.isArray(addons) ? addons : []
    });
  }
  return out;
}

function readSettings(setSheet) {
  const values = setSheet.getDataRange().getValues();
  const s = {
    bannerText: "INDEPENDENT KNITWEAR · MADE TO STAND OUT",
    announcement: "",
    preorderOpen: true,
    preorderNote: "PRE-ORDER OPEN",
    instagram: "",
    whatsapp: ""
  };
  for (let i = 1; i < values.length; i++) {
    const k = String(values[i][0] || "").trim();
    if (!k) continue;
    let v = values[i][1];
    if (k === "preorderOpen") {
      s[k] = String(v).toLowerCase() === "true" || v === true;
    } else {
      s[k] = String(v ?? "");
    }
  }
  return s;
}

function readOrders(ordSheet) {
  const values = ordSheet.getDataRange().getValues();
  if (values.length <= 1) return [];
  const list = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[0]) continue;
    let items = [];
    try { items = JSON.parse(r[7] || "[]"); } catch (e) { items = []; }
    list.push({
      docId: String(r[0]),
      orderCode: String(r[1] || ""),
      customerName: String(r[2] || ""),
      whatsapp: String(r[3] || ""),
      instagram: String(r[4] || ""),
      notes: String(r[5] || ""),
      referenceUrl: String(r[6] || ""),
      items: Array.isArray(items) ? items : [],
      totalPrice: Number(r[8] || 0),
      status: String(r[9] || "PENDING"),
      createdAt: String(r[10] || "")
    });
  }
  return list.reverse();
}

function isAuthorized(token) {
  return token && String(token) === SECRET_TOKEN;
}

function doGet(e) {
  try {
    const { prodSheet, setSheet, ordSheet } = getDb();
    const action = (e && e.parameter && e.parameter.action) || "state";
    const token = (e && e.parameter && e.parameter.token) || "";

    if (action === "state") {
      return jsonOut({
        ok: true,
        products: readProducts(prodSheet),
        settings: readSettings(setSheet)
      });
    }

    if (action === "admin_data") {
      if (!isAuthorized(token)) return jsonOut({ ok: false, error: "Unauthorized" });
      return jsonOut({
        ok: true,
        products: readProducts(prodSheet),
        settings: readSettings(setSheet),
        orders: readOrders(ordSheet)
      });
    if (action === "track_order"){
      const code = String((e && e.parameter && e.parameter.code) || "").trim().toUpperCase();
      if (!code) return jsonOut({ ok: false, error: "Masukkan kode pesanan." });

      const orders = readOrders(ordSheet);
      const found = orders.find(o => String(o.orderCode || "").trim().toUpperCase() === code);

      if (!found) {
        return jsonOut({ ok: false, error: "Kode pesanan tidak ditemukan." });
      }

      return jsonOut({
        ok: true,
        order: {
          orderCode: found.orderCode,
          customerName: found.customerName,
          items: found.items,
          totalPrice: found.totalPrice,
          status: found.status,
          createdAt: found.createdAt
        }
      });
    }
    return jsonOut({ ok: false, error: "Unknown action" });
  } catch (err) {
    return jsonOut({ ok: false, error: err.message });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const { prodSheet, setSheet, ordSheet } = getDb();
    const raw = (e && e.postData && e.postData.contents) || "{}";
    const body = JSON.parse(raw);
    const action = body.action || "";

    if (action === "create_order") {
      const o = body.order || {};
      const customerName = String(o.customerName || "").trim();
      const whatsapp = String(o.whatsapp || "").trim();
      const instagram = String(o.instagram || "").trim();
      const items = Array.isArray(o.items) ? o.items : [];
      const totalPrice = Number(o.totalPrice || 0);

      if (customerName.length < 2 || whatsapp.length < 8 || instagram.length < 2 || items.length < 1 || isNaN(totalPrice) || totalPrice < 0) {
        return jsonOut({ ok: false, error: "Data pesanan tidak valid." });
      }

      const docId = "ord_" + Date.now() + "_" + Math.floor(Math.random() * 1000);
      const orderCode = String(o.orderCode || ("DNL-" + Date.now().toString().slice(-7)));
      const notes = String(o.notes || "").trim();
      const refData = String(o.referenceData || "").trim();
      const createdAt = new Date().toISOString();

      ordSheet.appendRow([
        docId,
        orderCode,
        customerName,
        whatsapp,
        instagram,
        notes,
        refData,
        JSON.stringify(items),
        totalPrice,
        "PENDING",
        createdAt
      ]);

      return jsonOut({ ok: true, orderCode: orderCode });
    }

    if (!isAuthorized(body.token)) {
      return jsonOut({ ok: false, error: "Unauthorized" });
    }

    if (action === "upsert_product") {
      const p = body.product || {};
      const id = String(p.id || ("prod_" + Date.now()));
      const values = prodSheet.getDataRange().getValues();
      let foundRow = -1;
      for (let i = 1; i < values.length; i++) {
        if (String(values[i][0]) === id) { foundRow = i + 1; break; }
      }
      const rowData = [
        id,
        String(p.name || "").trim(),
        String(p.desc || "").trim(),
        String(p.category || "BALACLAVA").trim().toUpperCase(),
        Math.max(0, Number(p.price || 0)),
        Math.max(0, Math.floor(Number(p.stock ?? 0))),
        String(p.image || "assets/pink-knit.jpeg").trim(),
        p.visible !== false,
        JSON.stringify(Array.isArray(p.addons) ? p.addons : []),
        new Date().toISOString()
      ];
      if (foundRow > 0) {
        prodSheet.getRange(foundRow, 1, 1, 10).setValues([rowData]);
      } else {
        prodSheet.appendRow(rowData);
      }
      return jsonOut({ ok: true, id: id });
    }

    if (action === "delete_product") {
      const id = String(body.id || "");
      const values = prodSheet.getDataRange().getValues();
      for (let i = 1; i < values.length; i++) {
        if (String(values[i][0]) === id) {
          prodSheet.deleteRow(i + 1);
          break;
        }
      }
      return jsonOut({ ok: true });
    }

    if (action === "save_settings") {
      const s = body.settings || {};
      const entries = {
        bannerText: String(s.bannerText ?? ""),
        announcement: String(s.announcement ?? ""),
        preorderOpen: String(s.preorderOpen !== false),
        preorderNote: String(s.preorderNote ?? "PRE-ORDER OPEN"),
        instagram: String(s.instagram ?? ""),
        whatsapp: String(s.whatsapp ?? "")
      };
      setSheet.clear();
      setSheet.appendRow(["key", "value"]);
      Object.keys(entries).forEach(k => setSheet.appendRow([k, entries[k]]));
      return jsonOut({ ok: true });
    }

    if (action === "update_order_status") {
      const docId = String(body.docId || "");
      const status = String(body.status || "PENDING");
      const values = ordSheet.getDataRange().getValues();
      for (let i = 1; i < values.length; i++) {
        if (String(values[i][0]) === docId) {
          ordSheet.getRange(i + 1, 10).setValue(status);
          break;
        }
      }
      return jsonOut({ ok: true });
    }

    return jsonOut({ ok: false, error: "Invalid action" });
  } catch (err) {
    return jsonOut({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}
