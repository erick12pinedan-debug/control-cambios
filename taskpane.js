/* Control de cambios – Laboratorio  (versión 2: roles y autorización)
 *
 * - Vigila las celdas de ingreso manual de las hojas diarias ("21-05-2026", ...).
 * - Semáforo con formato condicional y registro en "Contrl. Cambios".
 * - Cada persona inicia sesión con usuario y contraseña. Si edita una celda que
 *   pertenece a otro puesto, la edición se revierte y aparece una ventana que pide
 *   el usuario y la contraseña de alguien de ese puesto. Si no se autoriza, queda
 *   revertida y se registra como NO AUTORIZADO.
 *
 * Estado por hoja (oculto, filas 1003-1200 de cada hoja):
 *   A1003 id de la hoja · B1003 "CFv1" · fila+1000 semáforo · fila+1100 hora inicial
 * Gestión Calidad Laboratorio (rol ADMIN): único usuario que crea usuarios y pone o cambia
 * contraseñas. No tiene celdas propias; solo administra.
 * Usuarios: hoja "Usuarios" (muy oculta). Las contraseñas se guardan como hash
 * PBKDF2-SHA256 con sal; nunca en texto.
 */

// ---------- Configuración ----------
const LOG_SHEET = "Contrl. Cambios";
const USERS_SHEET = "Usuarios";
const DATE_SHEET = /^\d{2}-\d{2}-\d{4}/;
const MIN_RED = 3;
const MIN_YELLOW = 5;
const OFFSET_S = 1000;
const OFFSET_T = 1100;
const GUARD_ROW = 1003;
const HIDE_ROWS = "1003:1200";
const CF_FLAG = "CFv1";
const COLORS = { 1: "#92D050", 2: "#FFE066", 3: "#FF4D4D" };
const MIN_PASSWORD = 8;
const MAX_ATTEMPTS = 3;
const DIALOG_TIMEOUT_MS = 120000;
const GRANT_MS = 30000;

const ROLES = {
  ADMIN: "Gestión Calidad Laboratorio",
  ESPECIALES: "Analista de especiales",
  MUESTREO: "Muestrero",
  FABRICA: "Analista de fábrica",
  SUPERVISOR: "Supervisor de calidad"
};

const WATCHED = [
  "B5:C15", "F5:G15", "J5:K15", "O5:P15", "S5:T15", "W5:W15", "Y5:Y15", "AD5:AD15", "AF5:AG15",
  "A22:D33", "H22:M33", "R22:U33", "AA22:AD26", "AH22:AJ26", "AA31:AD34", "AH31:AJ34",
  "A39:D51", "H39:K51", "O39:R51", "W39:Z51",
  "A58:D65", "H58:J65", "N58:R65", "W58:Z65"
];

// Puestos con celdas propias (índices base 0). Todo lo demás vigilado es de FABRICA.
const ROLE_AREAS = [
  { role: "ESPECIALES", r1: 21, r2: 32, c1: 7, c2: 8 },   // H22:I33
  { role: "MUESTREO", r1: 57, r2: 64, c1: 13, c2: 14 }    // N58:O65
];
function ownerRole(row0, col0) {
  for (const a of ROLE_AREAS) {
    if (row0 >= a.r1 && row0 <= a.r2 && col0 >= a.c1 && col0 <= a.c2) return a.role;
  }
  return "FABRICA";
}

// ---------- Estado en memoria ----------
const cache = new Map();        // "idHoja|fila,col" -> último valor conocido
const readySheets = new Set();
const ignore = new Set();       // escrituras propias (reversiones) que no se procesan
const grants = new Map();       // autorizaciones concedidas: clave -> { by, exp }
let usersCache = { count: 0, hasAdmin: false, list: [] };
let session = null;             // { name, role }
let queue = Promise.resolve();

// ---------- Utilidades ----------
function colName(i0) {
  let n = i0 + 1, s = "";
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}
function isEmpty(v) { return v === "" || v === null || v === undefined; }
function same(a, b) { return String(isEmpty(a) ? "" : a) === String(isEmpty(b) ? "" : b); }
function safe(v) { return typeof v === "string" && /^[=+\-@]/.test(v) ? "'" + v : v; }
function toSerial(ms) { return (ms - new Date(ms).getTimezoneOffset() * 60000) / 86400000 + 25569; }
function minRow(address) {
  const rows = (address.split("!").pop().match(/\d+/g) || []).map(Number);
  return rows.length ? Math.min(...rows) : 0;
}
function accessEnabled() { return usersCache.count > 0; }
function sessionName() { return session ? session.name : "(sin sesión)"; }
function $(id) { return document.getElementById(id); }

function ui(msg, kind) {
  const ul = $("registro");
  if (!ul) return;
  const li = document.createElement("li");
  if (kind === "err") li.className = "err";
  li.textContent = new Date().toLocaleTimeString() + " – " + msg;
  ul.insertBefore(li, ul.firstChild);
  while (ul.children.length > 60) ul.removeChild(ul.lastChild);
}
function estado(msg, cls) {
  const el = $("estado");
  if (el) { el.textContent = msg; el.className = cls || ""; }
}

// ---------- Contraseñas ----------
const enc = new TextEncoder();
function toHex(buf) { return [...new Uint8Array(buf)].map(b => b.toString(16).padStart(2, "0")).join(""); }
function newSalt() { const a = new Uint8Array(16); crypto.getRandomValues(a); return toHex(a); }
async function hashPassword(password, saltHex) {
  const key = await crypto.subtle.importKey("raw", enc.encode(password), "PBKDF2", false, ["deriveBits"]);
  const bits = await crypto.subtle.deriveBits(
    { name: "PBKDF2", salt: enc.encode(saltHex), iterations: 100000, hash: "SHA-256" }, key, 256);
  return toHex(bits);
}

// ---------- Usuarios (hoja "Usuarios", muy oculta) ----------
async function readUsers(ctx) {
  const sh = ctx.workbook.worksheets.getItemOrNullObject(USERS_SHEET);
  await ctx.sync();
  if (sh.isNullObject) return [];
  const used = sh.getUsedRangeOrNullObject(true);
  used.load("values");
  await ctx.sync();
  if (used.isNullObject) return [];
  return used.values.slice(1)
    .map((v, i) => ({ row: i + 2, name: String(v[0]), role: String(v[1]), salt: String(v[2]),
      hash: String(v[3]), active: String(v[4]).toUpperCase() === "SI" }))
    .filter(u => u.name);
}

async function ensureUsersSheet(ctx) {
  let sh = ctx.workbook.worksheets.getItemOrNullObject(USERS_SHEET);
  await ctx.sync();
  if (sh.isNullObject) {
    sh = ctx.workbook.worksheets.add(USERS_SHEET);
    sh.getRange("A1:E1").values = [["Usuario", "Rol", "Sal", "Hash", "Activo"]];
    await ctx.sync();
    sh.visibility = Excel.SheetVisibility.veryHidden;
    await ctx.sync();
  }
  return sh;
}

async function refreshUsers() {
  await Excel.run(async ctx => {
    const all = await readUsers(ctx);
    const active = all.filter(u => u.active);
    usersCache = { count: active.length, hasAdmin: active.some(u => u.role === "ADMIN"),
      list: active.map(u => ({ name: u.name, role: u.role })) };
  });
  renderPanel();
}

async function verifyCredentials(name, password, requiredRole) {
  return Excel.run(async ctx => {
    const all = await readUsers(ctx);
    const u = all.find(x => x.active && x.name.toLowerCase() === String(name).trim().toLowerCase());
    if (!u) return null;
    if (requiredRole && u.role !== requiredRole) return null;
    const h = await hashPassword(password, u.salt);
    return h === u.hash ? { name: u.name, role: u.role } : null;
  });
}

function validName(name) { return /^[^=+\-@'\s][^'|]{1,40}$/.test(name); }

async function addUser(name, role, password) {
  name = name.trim();
  if (!validName(name)) throw new Error("Nombre no válido.");
  if (!ROLES[role]) throw new Error("Rol no válido.");
  if (password.length < MIN_PASSWORD) throw new Error("La contraseña debe tener al menos " + MIN_PASSWORD + " caracteres.");
  await Excel.run(async ctx => {
    const sh = await ensureUsersSheet(ctx);
    const all = await readUsers(ctx);
    if (all.some(u => u.name.toLowerCase() === name.toLowerCase())) throw new Error("Ya existe un usuario con ese nombre.");
    if (role === "ADMIN" && all.some(u => u.role === "ADMIN")) {
      throw new Error("Solo puede existir un usuario de " + ROLES.ADMIN + ".");
    }
    const salt = newSalt();
    const hash = await hashPassword(password, salt);
    const used = sh.getUsedRangeOrNullObject(true);
    used.load("rowCount");
    await ctx.sync();
    const next = used.isNullObject ? 2 : used.rowCount + 1;
    sh.getRange("A" + next + ":E" + next).values = [[name, role, salt, hash, "SI"]];
    await ctx.sync();
  });
  await refreshUsers();
}

async function setUserActive(name, active) {
  await Excel.run(async ctx => {
    const sh = await ensureUsersSheet(ctx);
    const all = await readUsers(ctx);
    const u = all.find(x => x.name === name);
    if (!u) throw new Error("Usuario no encontrado.");
    if (!active && u.role === "ADMIN") {
      throw new Error("No se puede desactivar al usuario " + ROLES.ADMIN + ".");
    }
    sh.getRange("E" + u.row).values = [[active ? "SI" : "NO"]];
    await ctx.sync();
  });
  await refreshUsers();
}

async function changePassword(name, password) {
  if (password.length < MIN_PASSWORD) throw new Error("La contraseña debe tener al menos " + MIN_PASSWORD + " caracteres.");
  await Excel.run(async ctx => {
    const sh = await ensureUsersSheet(ctx);
    const all = await readUsers(ctx);
    const u = all.find(x => x.name === name);
    if (!u) throw new Error("Usuario no encontrado.");
    const salt = newSalt();
    const hash = await hashPassword(password, salt);
    sh.getRange("C" + u.row + ":D" + u.row).values = [[salt, hash]];
    await ctx.sync();
  });
}

// ---------- Sesión ----------
function saveSession() {
  try {
    if (session) sessionStorage.setItem("lab_sesion", JSON.stringify(session));
    else sessionStorage.removeItem("lab_sesion");
  } catch (e) { /* sin almacenamiento */ }
}
function loadSession() {
  try { session = JSON.parse(sessionStorage.getItem("lab_sesion") || "null"); } catch (e) { session = null; }
}

// ---------- Ventana de autorización ----------
function askAuthorization(roleKey, cells) {
  return new Promise(resolve => {
    const lista = cells.slice(0, 6).map(c => c.sheetName + "!" + c.cell).join(", ") +
      (cells.length > 6 ? " y " + (cells.length - 6) + " más" : "");
    const params = new URLSearchParams({
      rol: ROLES[roleKey], celdas: lista,
      quien: sessionName(), n: String(cells.length)
    });
    const url = new URL("dialog.html", window.location.href).href + "?" + params.toString();

    Office.context.ui.displayDialogAsync(url, { height: 58, width: 30, displayInIframe: true }, res => {
      if (res.status !== Office.AsyncResultStatus.Succeeded) {
        resolve({ ok: false, error: res.error && res.error.message });
        return;
      }
      const dlg = res.value;
      let done = false, attempts = 0;
      const timer = setTimeout(() => finish({ ok: false, timeout: true }), DIALOG_TIMEOUT_MS);
      function finish(r) {
        if (done) return;
        done = true;
        clearTimeout(timer);
        try { dlg.close(); } catch (e) { /* ya cerrada */ }
        resolve(r);
      }
      dlg.addEventHandler(Office.EventType.DialogMessageReceived, async arg => {
        let msg;
        try { msg = JSON.parse(arg.message); } catch (e) { return; }
        if (msg.type === "cancel") return finish({ ok: false, cancelled: true });
        if (msg.type === "login") {
          let u = null;
          try { u = await verifyCredentials(msg.user, msg.password, roleKey); } catch (e) { u = null; }
          if (u) return finish({ ok: true, user: u.name });
          attempts++;
          const left = MAX_ATTEMPTS - attempts;
          if (left <= 0) return finish({ ok: false, failed: true });
          try { dlg.messageChild(JSON.stringify({ type: "fail", left })); } catch (e) { /* cerrada */ }
        }
      });
      dlg.addEventHandler(Office.EventType.DialogEventReceived, () => finish({ ok: false, cancelled: true }));
    });
  });
}

// ---------- Preparación de cada hoja ----------
async function ensureSetup(ctx, sheet, force) {
  if (!force && readySheets.has(sheet.id)) return;
  const guard = sheet.getRange("A" + GUARD_ROW + ":B" + GUARD_ROW);
  guard.load("values");
  await ctx.sync();
  const [gId, gCf] = guard.values[0];

  if (force || gId !== sheet.id) {
    sheet.getRange("A" + GUARD_ROW + ":AM1200").clear(Excel.ClearApplyTo.contents);
    sheet.getRange("A" + GUARD_ROW + ":B" + GUARD_ROW).values = [[sheet.id, gCf || ""]];
    sheet.getRange(HIDE_ROWS).rowHidden = true;
    for (const k of [...cache.keys()]) if (k.startsWith(sheet.id + "|")) cache.delete(k);
  }
  if (gCf !== CF_FLAG) {
    for (const addr of WATCHED) {
      const topLeft = addr.split(":")[0];
      const col = topLeft.match(/[A-Z]+/)[0];
      const row = Number(topLeft.match(/\d+/)[0]);
      const range = sheet.getRange(addr);
      for (const code of [3, 2, 1]) {
        const cf = range.conditionalFormats.add(Excel.ConditionalFormatType.custom);
        cf.custom.rule.formula = "=" + col + (row + OFFSET_S) + "=" + code;
        cf.custom.format.fill.color = COLORS[code];
      }
    }
    sheet.getRange("B" + GUARD_ROW).values = [[CF_FLAG]];
  }
  await ctx.sync();
  await snapshot(ctx, sheet);
  readySheets.add(sheet.id);
}

async function snapshot(ctx, sheet) {
  const ranges = WATCHED.map(a => { const r = sheet.getRange(a); r.load("rowIndex,columnIndex,values"); return r; });
  await ctx.sync();
  for (const r of ranges) {
    r.values.forEach((row, i) => row.forEach((v, j) => {
      cache.set(sheet.id + "|" + (r.rowIndex + i) + "," + (r.columnIndex + j), v);
    }));
  }
}

// ---------- Procesamiento de cambios ----------
function onChanged(args) {
  const t = Date.now();
  queue = queue.then(() => processChange(args, t)).catch(e => ui("Error: " + e.message, "err"));
}

async function processChange(args, t) {
  if (args.changeType !== "RangeEdited") return;
  if (minRow(args.address) >= OFFSET_S) return;

  const pending = [];
  await Excel.run(async ctx => {
    const sheet = ctx.workbook.worksheets.getItem(args.worksheetId);
    sheet.load("name,id");
    await ctx.sync();
    if (!DATE_SHEET.test(sheet.name)) return;
    await ensureSetup(ctx, sheet, false);

    const edited = sheet.getRange(args.address);
    const inters = WATCHED.map(a => {
      const r = edited.getIntersectionOrNullObject(sheet.getRange(a));
      r.load("rowIndex,columnIndex,rowCount,columnCount,values");
      return r;
    });
    await ctx.sync();
    const hits = inters.filter(r => !r.isNullObject);
    if (!hits.length) return;

    const isRemote = args.source === "Remote";
    const sRanges = [], tRanges = [];
    if (!isRemote) {
      for (const r of hits) {
        const s = r.getOffsetRange(OFFSET_S, 0); s.load("values"); sRanges.push(s);
        const tt = r.getOffsetRange(OFFSET_T, 0); tt.load("values"); tRanges.push(tt);
      }
      await ctx.sync();
    }

    const nowSerial = toSerial(t);
    const logRows = [];
    const user = sessionName();
    const hasDetails = args.details && hits.length === 1 &&
      hits[0].rowCount === 1 && hits[0].columnCount === 1;

    hits.forEach((r, idx) => {
      let changedState = false;
      for (let i = 0; i < r.rowCount; i++) {
        for (let j = 0; j < r.columnCount; j++) {
          const row0 = r.rowIndex + i, col0 = r.columnIndex + j;
          const key = sheet.id + "|" + row0 + "," + col0;
          const after = r.values[i][j];
          const before = hasDetails ? args.details.valueBefore : cache.get(key);

          if (ignore.has(key)) { ignore.delete(key); cache.set(key, after); continue; }
          cache.set(key, after);
          if (isRemote || same(before, after)) continue;

          const cell = colName(col0) + (row0 + 1);
          const owner = ownerRole(row0, col0);
          let authBy = "";

          if (accessEnabled()) {
            const own = session && session.role === owner;
            if (!own) {
              const g = grants.get(key);
              if (g && g.exp > Date.now()) {
                authBy = g.by; grants.delete(key);
              } else {
                // Puesto distinto: se revierte y se pide autorización.
                pending.push({ sheetId: sheet.id, sheetName: sheet.name, row0, col0, cell, before, after, owner });
                ignore.add(key);
                cache.set(key, before);
                sheet.getRangeByIndexes(row0, col0, 1, 1).values = [[isEmpty(before) ? "" : safe(before)]];
                continue;
              }
            }
          }

          const first = Number(tRanges[idx].values[i][j]) || 0;
          const curS = Number(sRanges[idx].values[i][j]) || 0;

          if (!first && isEmpty(before) && !isEmpty(after)) {
            tRanges[idx].values[i][j] = nowSerial;
            sRanges[idx].values[i][j] = Math.max(curS, 1);
            changedState = true;
            ui(sheet.name + " " + cell + ": registro inicial (" + user + ")");
            continue;
          }

          let code, firstOut, estadoTxt = null;
          if (first) {
            const minutes = (nowSerial - first) * 1440;
            code = minutes <= MIN_RED ? 3 : minutes <= MIN_YELLOW ? 2 : 1;
            firstOut = first;
          } else {
            code = 2; firstOut = ""; estadoTxt = "SIN REGISTRO INICIAL";
          }
          sRanges[idx].values[i][j] = Math.max(curS, code);
          changedState = true;
          logRows.push({
            date: Math.floor(nowSerial), time: nowSerial - Math.floor(nowSerial),
            user, sheet: sheet.name, cell,
            before: isEmpty(before) ? "(vacío)" : before,
            after: isEmpty(after) ? "(vacío)" : after,
            first: firstOut, estadoTxt, authBy,
            multi: !hasDetails && !(r.rowCount === 1 && r.columnCount === 1)
          });
          ui(sheet.name + " " + cell + ": " + (isEmpty(before) ? "(vacío)" : before) + " → " +
             (isEmpty(after) ? "(vacío)" : after) + " [" + ({ 1: "verde", 2: "amarillo", 3: "rojo" })[code] + "]" +
             (authBy ? " autorizó " + authBy : ""));
        }
      }
      if (changedState) {
        r.getOffsetRange(OFFSET_S, 0).values = sRanges[idx].values;
        r.getOffsetRange(OFFSET_T, 0).values = tRanges[idx].values;
      }
    });

    if (logRows.length) await writeLog(ctx, logRows);
    await ctx.sync();
  });

  if (pending.length) await resolvePending(pending, t);
}

async function resolvePending(pending, t) {
  const groups = {};
  pending.forEach(p => { (groups[p.owner] = groups[p.owner] || []).push(p); });

  for (const role of Object.keys(groups)) {
    const list = groups[role];
    ui("Edición de otro puesto (" + ROLES[role] + "): " + list.map(p => p.cell).join(", ") + ". Se pide autorización.");
    const res = await askAuthorization(role, list);

    if (res.ok) {
      await Excel.run(async ctx => {
        const sh = ctx.workbook.worksheets.getItem(list[0].sheetId);
        list.forEach(p => {
          grants.set(p.sheetId + "|" + p.row0 + "," + p.col0, { by: res.user, exp: Date.now() + GRANT_MS });
          sh.getRangeByIndexes(p.row0, p.col0, 1, 1).values = [[isEmpty(p.after) ? "" : safe(p.after)]];
        });
        await ctx.sync();
      });
    } else {
      const motivo = res.failed ? "contraseña incorrecta" : res.timeout ? "sin respuesta" :
        res.error ? "no se pudo abrir la ventana: " + res.error : "cancelado";
      ui("NO AUTORIZADO (" + motivo + "): " + list.map(p => p.cell).join(", ") + ". Se restauró el valor anterior.", "err");
      const nowSerial = toSerial(Date.now());
      const items = list.map(p => ({
        date: Math.floor(nowSerial), time: nowSerial - Math.floor(nowSerial),
        user: sessionName(), sheet: p.sheetName, cell: p.cell,
        before: isEmpty(p.before) ? "(vacío)" : p.before,
        after: isEmpty(p.after) ? "(vacío)" : p.after,
        first: "", estadoTxt: "NO AUTORIZADO (" + motivo + ")", authBy: "", multi: false
      }));
      await Excel.run(async ctx => { await writeLog(ctx, items); await ctx.sync(); });
    }
  }
}

async function writeLog(ctx, items) {
  let log = ctx.workbook.worksheets.getItemOrNullObject(LOG_SHEET);
  await ctx.sync();
  if (log.isNullObject) {
    log = ctx.workbook.worksheets.add(LOG_SHEET);
    log.getRange("A1:K1").values = [["Fecha", "Hora", "Usuario", "Hoja", "Celda", "Valor anterior",
      "Valor nuevo", "Fecha y hora inicial", "Tiempo transcurrido", "Estado ", "Autorizado por"]];
    await ctx.sync();
  } else {
    const k1 = log.getRange("K1");
    k1.load("values");
    await ctx.sync();
    if (isEmpty(k1.values[0][0])) k1.values = [["Autorizado por"]];
  }
  const colA = log.getRange("A:A").getUsedRangeOrNullObject(true);
  colA.load("rowCount");
  await ctx.sync();
  const start = colA.isNullObject ? 2 : colA.rowCount + 1;

  const rows = items.map((it, k) => {
    const r = start + k;
    return [
      it.date, it.time, it.user, "'" + it.sheet, it.cell + (it.multi ? " (pegado/múltiple)" : ""),
      safe(it.before), safe(it.after), it.first,
      '=IF(H' + r + '="","",(A' + r + '+B' + r + '-H' + r + ')*1440)',
      it.estadoTxt ||
        '=IF(I' + r + '="","SIN CAMBIOS",IF(I' + r + '<=3,"CAMBIOS",IF(I' + r + '<=5,"POSIBLE CAMBIO","SIN CAMBIOS")))',
      it.authBy || ""
    ];
  });
  const target = log.getRange("A" + start + ":K" + (start + rows.length - 1));
  target.formulas = rows;
  target.numberFormat = rows.map(() => ["dd/mm/yyyy", "hh:mm:ss", "General", "@", "General",
    "General", "General", "dd/mm/yyyy hh:mm:ss", "0.00", "General", "General"]);
}

// ---------- Eventos de hoja y preparación manual ----------
async function onActivated(args) {
  queue = queue.then(async () => {
    await Excel.run(async ctx => {
      const sheet = ctx.workbook.worksheets.getItem(args.worksheetId);
      sheet.load("name,id");
      await ctx.sync();
      if (DATE_SHEET.test(sheet.name)) {
        await ensureSetup(ctx, sheet, false);
        estado("Vigilando: " + sheet.name, "ok");
      }
    });
  }).catch(e => ui("Error al activar hoja: " + e.message, "err"));
}

async function prepareActive() {
  await Excel.run(async ctx => {
    const sheet = ctx.workbook.worksheets.getActiveWorksheet();
    sheet.load("name,id");
    await ctx.sync();
    if (!DATE_SHEET.test(sheet.name)) {
      ui("La hoja activa (" + sheet.name + ") no es una hoja diaria.", "err");
      return;
    }
    readySheets.delete(sheet.id);
    await ensureSetup(ctx, sheet, true);
    ui("Semáforo reiniciado en " + sheet.name);
  });
}

// ---------- Panel ----------
function renderPanel() {
  const first = $("seccionInicial"), login = $("seccionSesion"), admin = $("seccionAdmin");
  if (!first) return;
  const enabled = accessEnabled();
  // Se muestra la creación de Gestión Calidad Laboratorio si aún no existe: con 0 usuarios,
  // o (instalaciones previas) si ya hay usuarios y quien inició sesión es Supervisor de calidad.
  const canCreateAdmin = !usersCache.hasAdmin && (!enabled || (session && session.role === "SUPERVISOR"));
  first.style.display = canCreateAdmin ? "block" : "none";
  login.style.display = enabled ? "block" : "none";

  const isAdmin = session && session.role === "ADMIN";
  admin.style.display = enabled && isAdmin ? "block" : "none";

  $("sesionActual").textContent = session
    ? "Sesión: " + session.name + " (" + ROLES[session.role] + ")"
    : "Sin sesión iniciada";
  $("formLogin").style.display = session ? "none" : "block";
  $("cerrarSesion").style.display = session ? "inline-block" : "none";

  const fill = id => {
    const sel = $(id);
    if (!sel) return;
    const cur = sel.value;
    sel.innerHTML = "";
    usersCache.list.forEach(u => {
      const o = document.createElement("option");
      o.value = u.name; o.textContent = u.name + " – " + ROLES[u.role];
      sel.appendChild(o);
    });
    if ([...sel.options].some(o => o.value === cur)) sel.value = cur;
  };
  fill("selUsuario"); fill("selAdminUsuario");

  if (!enabled) estado("Control de acceso desactivado: cree el usuario " + ROLES.ADMIN + ".", "err");
  else if (!usersCache.hasAdmin && !session) estado("Falta el usuario " + ROLES.ADMIN + ". Inicie sesión como Supervisor de calidad para crearlo.", "err");
  else if (!session) estado("Inicie sesión para registrar datos.", "err");
  else estado("Sesión: " + session.name + " (" + ROLES[session.role] + ")", "ok");
}

function guard(fn) {
  return async () => {
    try { await fn(); } catch (e) { ui("Error: " + e.message, "err"); }
  };
}

function wirePanel() {
  const rolSel = $("nuevoRol");
  if (rolSel) Object.keys(ROLES).filter(k => k !== "ADMIN").forEach(k => {
    const o = document.createElement("option"); o.value = k; o.textContent = ROLES[k]; rolSel.appendChild(o);
  });

  $("crearSupervisor").onclick = guard(async () => {
    if (usersCache.hasAdmin) throw new Error("Ya existe el usuario " + ROLES.ADMIN + ".");
    if (usersCache.count > 0 && !(session && session.role === "SUPERVISOR")) {
      throw new Error("Inicie sesión como Supervisor de calidad para crear este usuario.");
    }
    await addUser(ROLES.ADMIN, "ADMIN", $("supClave").value);
    $("supClave").value = "";
    ui("Usuario " + ROLES.ADMIN + " creado. Ahora inicie sesión.");
  });

  $("iniciarSesion").onclick = guard(async () => {
    const name = $("selUsuario").value, pw = $("clave").value;
    const u = await verifyCredentials(name, pw, null);
    $("clave").value = "";
    if (!u) throw new Error("Usuario o contraseña incorrectos.");
    session = u; saveSession(); renderPanel();
    ui("Sesión iniciada: " + u.name + " (" + ROLES[u.role] + ")");
  });
  $("cerrarSesion").onclick = () => { session = null; saveSession(); renderPanel(); ui("Sesión cerrada."); };

  $("agregarUsuario").onclick = guard(async () => {
    if (!session || session.role !== "ADMIN") throw new Error("Solo " + ROLES.ADMIN + " puede hacer esto.");
    await addUser($("nuevoNombre").value, $("nuevoRol").value, $("nuevaClave").value);
    $("nuevoNombre").value = ""; $("nuevaClave").value = "";
    ui("Usuario agregado.");
  });
  $("desactivarUsuario").onclick = guard(async () => {
    if (!session || session.role !== "ADMIN") throw new Error("Solo " + ROLES.ADMIN + " puede hacer esto.");
    const n = $("selAdminUsuario").value;
    if (session && n === session.name) throw new Error("No puede desactivar su propio usuario.");
    await setUserActive(n, false);
    ui("Usuario desactivado: " + n);
  });
  $("cambiarClave").onclick = guard(async () => {
    if (!session || session.role !== "ADMIN") throw new Error("Solo " + ROLES.ADMIN + " puede hacer esto.");
    await changePassword($("selAdminUsuario").value, $("claveNueva").value);
    $("claveNueva").value = "";
    ui("Contraseña cambiada.");
  });

  $("preparar").onclick = () => { $("confirmar").style.display = "block"; };
  $("confirmarNo").onclick = () => { $("confirmar").style.display = "none"; };
  $("confirmarSi").onclick = () => {
    $("confirmar").style.display = "none";
    queue = queue.then(prepareActive).catch(e => ui("Error: " + e.message, "err"));
  };
}

Office.onReady(async info => {
  if (info.host !== Office.HostType.Excel) return;
  loadSession();
  wirePanel();

  try {
    if (Office.addin && Office.addin.setStartupBehavior) {
      await Office.addin.setStartupBehavior(Office.StartupBehavior.load);
    }
  } catch (e) { ui("No se pudo activar la carga automática: " + e.message, "err"); }

  try {
    await Excel.run(async ctx => {
      ctx.workbook.worksheets.onChanged.add(onChanged);
      ctx.workbook.worksheets.onActivated.add(onActivated);
      const active = ctx.workbook.worksheets.getActiveWorksheet();
      active.load("name,id");
      await ctx.sync();
      if (DATE_SHEET.test(active.name)) await ensureSetup(ctx, active, false);
    });
    await refreshUsers();
    // Si la sesión guardada ya no es válida (usuario desactivado), se cierra.
    if (session && !usersCache.list.some(u => u.name === session.name)) { session = null; saveSession(); }
    renderPanel();
  } catch (e) {
    estado("No se pudo iniciar: " + e.message, "err");
  }
});
