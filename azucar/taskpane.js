/* Control de cambios – Azúcar Blanco
 *
 * - Vigila las celdas de ingreso de las hojas de análisis (ver WATCH).
 * - Registra TODOS los cambios (incluido el primer registro) en "Control de Cambios".
 * - Semáforo con formato condicional: verde (sin cambios), rojo (cambio de 0 a 3 min
 *   tras el primer registro), amarillo (más de 3 a 5 min).
 * - Cuando una celda se cambia MÁS DE 3 VECES, el cambio se revierte y se exige la
 *   contraseña de un Analista de especiales, un Supervisor de calidad o Gestión Calidad Laboratorio.
 *   Mientras no se autorice, la celda conserva el valor anterior; al autorizar, queda el valor
 *   que se intentó escribir.
 * - Puestos: Gestión Calidad Laboratorio (único que crea usuarios y contraseñas),
 *   Supervisor de calidad y Analista de especiales (dueño de todas las celdas).
 *
 * Estado oculto en columnas a la derecha de cada hoja vigilada (misma fila que la celda):
 *   +100 columnas semáforo (1 verde, 2 amarillo, 3 rojo)
 *   +200 columnas hora del primer registro (número de serie de Excel)
 *   +300 columnas cantidad de cambios desde el último desbloqueo
 *   fila 1, columna 401: id de la hoja y marca de reglas (detecta copias)
 */

// ---------- Configuración ----------
const LOG_SHEET = "Control de Cambios";
const USERS_SHEET = "Usuarios";
const MIN_RED = 3;
const MIN_YELLOW = 5;
const MAX_CHANGES = 3;          // al cambiar por 4.ª vez se exige contraseña
const COL_S = 100, COL_T = 200, COL_C = 300, COL_GUARD = 400;
const CF_FLAG = "CFv1";
const COLORS = { 1: "#92D050", 2: "#FFE066", 3: "#FF4D4D" };
const MIN_PASSWORD = 8;
const MAX_ATTEMPTS = 3;
const DIALOG_TIMEOUT_MS = 120000;
const GRANT_MS = 30000;

const ROLES = {
  ADMIN: "Gestión Calidad Laboratorio",
  SUPERVISOR: "Supervisor de calidad",
  ESPECIALES: "Analista de especiales"
};
const OWNER_ROLE = "ESPECIALES";               // dueño de todas las celdas vigiladas
const UNLOCK_ROLES = ["ESPECIALES", "SUPERVISOR", "ADMIN"];  // quienes pueden desbloquear

const WATCH = {
  "LC-R-PT04-02 AC-CA Recep": ["A10:A64", "B10", "C10:I64"],
  "Realización de ensayos": ["B12:J66"],
  "LC-PTE02 COLOR": ["C3:H1200"],
  "LC-PTE04 HUMEDAD": ["C4:E57"],
  "LC-PTE05 CENIZAS": ["C3:D57", "F3:F57"],
  "LC-PTE06 SULFITOS": ["B7:D61"],
  "LC-PTE10 MAT INSOL GOOCH": ["C3:E57"],
  "LC-PTE09 Turbidez": ["D3:F77"],
  "Vitamina A": ["B4:E58"],
  "HOJA DE DATOS": ["A5:F27"],
  "Partícula Malla 20": ["B8:D62"]
};

// ---------- Estado en memoria ----------
const cache = new Map();
const readySheets = new Set();
const unsupported = new Set();
const ignore = new Set();
const grants = new Map();   // "clave|KIND" -> { by, exp }
let usersCache = { count: 0, hasAdmin: false, list: [] };
let session = null;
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

// allowedRoles: arreglo de claves de rol aceptadas (null = cualquiera)
async function verifyCredentials(name, password, allowedRoles) {
  return Excel.run(async ctx => {
    const all = await readUsers(ctx);
    const u = all.find(x => x.active && x.name.toLowerCase() === String(name).trim().toLowerCase());
    if (!u) return null;
    if (allowedRoles && !allowedRoles.includes(u.role)) return null;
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
    if (!active && u.role === "ADMIN") throw new Error("No se puede desactivar al usuario " + ROLES.ADMIN + ".");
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
    if (session) sessionStorage.setItem("lab_sesion_az", JSON.stringify(session));
    else sessionStorage.removeItem("lab_sesion_az");
  } catch (e) { /* sin almacenamiento */ }
}
function loadSession() {
  try { session = JSON.parse(sessionStorage.getItem("lab_sesion_az") || "null"); } catch (e) { session = null; }
}

// ---------- Ventana de autorización ----------
// kind: "ROL" (celda de otro puesto) o "BLOQ" (más de 3 cambios)
function askAuthorization(kind, allowedRoles, cells) {
  return new Promise(resolve => {
    const lista = cells.slice(0, 6).map(c => c.sheetName + "!" + c.cell).join(", ") +
      (cells.length > 6 ? " y " + (cells.length - 6) + " más" : "");
    const nombres = allowedRoles.map(r => ROLES[r]);
    const quienes = nombres.length > 1 ? nombres.slice(0, -1).join(", ") + " o " + nombres[nombres.length - 1] : nombres[0];
    const params = new URLSearchParams({
      titulo: kind === "BLOQ" ? "Celda bloqueada: más de " + MAX_CHANGES + " cambios" : "Autorización requerida",
      msg: kind === "BLOQ"
        ? "Se intentó cambiar por " + (MAX_CHANGES + 1) + ".ª vez (o más) el valor de las celdas indicadas. Para desbloquear, ingrese el usuario y la contraseña de: " + quienes + "."
        : "Esas celdas corresponden a: " + quienes + ". Ingrese su usuario y contraseña.",
      celdas: lista, quien: sessionName()
    });
    const url = new URL("dialog.html", window.location.href).href + "?" + params.toString();

    Office.context.ui.displayDialogAsync(url, { height: 60, width: 30, displayInIframe: true }, res => {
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
          try { u = await verifyCredentials(msg.user, msg.password, allowedRoles); } catch (e) { u = null; }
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
// Devuelve false si la hoja no se puede vigilar (por ejemplo, protegida).
async function ensureSetup(ctx, sheet, force) {
  if (unsupported.has(sheet.id)) return false;
  if (!force && readySheets.has(sheet.id)) return true;

  sheet.protection.load("protected");
  const guard = sheet.getRangeByIndexes(0, COL_GUARD, 1, 2);
  guard.load("values");
  await ctx.sync();
  if (sheet.protection.protected) {
    unsupported.add(sheet.id);
    ui("La hoja \"" + sheet.name + "\" está protegida: no se puede vigilar. Desprotéjala y vuelva a activarla.", "err");
    return false;
  }
  const [gId, gCf] = guard.values[0];

  if (force || gId !== sheet.id) {
    // Hoja nueva o copia: se borra el estado heredado.
    sheet.getRange(colName(COL_S) + ":" + colName(COL_GUARD + 5)).clear(Excel.ClearApplyTo.contents);
    sheet.getRangeByIndexes(0, COL_GUARD, 1, 2).values = [[sheet.id, gCf || ""]];
    sheet.getRangeByIndexes(0, COL_S, 1, COL_GUARD + 6 - COL_S).columnHidden = true;
    for (const k of [...cache.keys()]) if (k.startsWith(sheet.id + "|")) cache.delete(k);
  }
  if (gCf !== CF_FLAG) {
    for (const addr of WATCH[sheet.name]) {
      const topLeft = addr.split(":")[0];
      const col = topLeft.match(/[A-Z]+/)[0];
      const row = Number(topLeft.match(/\d+/)[0]);
      const colIdx = [...col].reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) - 1;
      const sCol = colName(colIdx + COL_S);
      const range = sheet.getRange(addr);
      for (const code of [3, 2, 1]) {
        const cf = range.conditionalFormats.add(Excel.ConditionalFormatType.custom);
        cf.custom.rule.formula = "=" + sCol + row + "=" + code;
        cf.custom.format.fill.color = COLORS[code];
      }
    }
    sheet.getRangeByIndexes(0, COL_GUARD + 1, 1, 1).values = [[CF_FLAG]];
  }
  await ctx.sync();
  await snapshot(ctx, sheet);
  readySheets.add(sheet.id);
  return true;
}

async function snapshot(ctx, sheet) {
  const ranges = WATCH[sheet.name].map(a => { const r = sheet.getRange(a); r.load("rowIndex,columnIndex,values"); return r; });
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

function useGrant(key, kind) {
  const g = grants.get(key + "|" + kind);
  if (g && g.exp > Date.now()) { grants.delete(key + "|" + kind); return g; }
  return null;
}

async function processChange(args, t) {
  if (args.changeType !== "RangeEdited") return;

  const pending = [];
  await Excel.run(async ctx => {
    const sheet = ctx.workbook.worksheets.getItem(args.worksheetId);
    sheet.load("name,id");
    await ctx.sync();
    const areas = WATCH[sheet.name];
    if (!areas) return;
    if (!(await ensureSetup(ctx, sheet, false))) return;

    const edited = sheet.getRange(args.address);
    const inters = areas.map(a => {
      const r = edited.getIntersectionOrNullObject(sheet.getRange(a));
      r.load("rowIndex,columnIndex,rowCount,columnCount,values");
      return r;
    });
    await ctx.sync();
    const hits = inters.filter(r => !r.isNullObject);
    if (!hits.length) return;

    const isRemote = args.source === "Remote";
    const sR = [], tR = [], cR = [];
    if (!isRemote) {
      for (const r of hits) {
        const a = r.getOffsetRange(0, COL_S); a.load("values"); sR.push(a);
        const b = r.getOffsetRange(0, COL_T); b.load("values"); tR.push(b);
        const c = r.getOffsetRange(0, COL_C); c.load("values"); cR.push(c);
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
          const first = Number(tR[idx].values[i][j]) || 0;
          const curS = Number(sR[idx].values[i][j]) || 0;
          let cnt = Number(cR[idx].values[i][j]) || 0;
          const isFirstEntry = !first && isEmpty(before) && !isEmpty(after);

          // ¿Requiere autorización?
          let authBy = "", unlocked = false;
          if (accessEnabled()) {
            const needs = [];
            if (!(session && session.role === OWNER_ROLE)) {
              const g = useGrant(key, "ROL");
              if (g) authBy = g.by; else needs.push("ROL");
            }
            if (!isFirstEntry && cnt >= MAX_CHANGES) {
              const g = useGrant(key, "BLOQ");
              if (g) { authBy = g.by; unlocked = true; } else needs.push("BLOQ");
            }
            if (needs.length) {
              pending.push({ sheetId: sheet.id, sheetName: sheet.name, row0, col0, cell, before, after, needs, cnt });
              ignore.add(key);
              cache.set(key, before);
              sheet.getRangeByIndexes(row0, col0, 1, 1).values = [[isEmpty(before) ? "" : safe(before)]];
              continue;
            }
          }

          if (isFirstEntry) {
            tR[idx].values[i][j] = nowSerial;
            sR[idx].values[i][j] = Math.max(curS, 1);
            cR[idx].values[i][j] = 0;
            changedState = true;
            logRows.push({ date: Math.floor(nowSerial), time: nowSerial - Math.floor(nowSerial), user,
              sheet: sheet.name, cell, before: "(vacío)", after: isEmpty(after) ? "(vacío)" : after,
              first: nowSerial, estadoTxt: "REGISTRO INICIAL", authBy, n: 0,
              obs: "Registro inicial", multi: !hasDetails && !(r.rowCount === 1 && r.columnCount === 1) });
            ui(sheet.name + " " + cell + ": registro inicial (" + user + ")");
            continue;
          }

          if (unlocked) cnt = 0; // tras el desbloqueo, el contador vuelve a empezar
          cnt += 1;
          let code, firstOut, estadoTxt = null;
          if (first) {
            const minutes = (nowSerial - first) * 1440;
            code = minutes <= MIN_RED ? 3 : minutes <= MIN_YELLOW ? 2 : 1;
            firstOut = first;
          } else {
            code = 2; firstOut = ""; estadoTxt = "SIN REGISTRO INICIAL";
          }
          sR[idx].values[i][j] = Math.max(curS, code);
          cR[idx].values[i][j] = cnt;
          changedState = true;
          const obs = unlocked ? "Desbloqueo tras más de " + MAX_CHANGES + " cambios" : (authBy ? "Autorización de puesto" : "");
          logRows.push({ date: Math.floor(nowSerial), time: nowSerial - Math.floor(nowSerial), user,
            sheet: sheet.name, cell,
            before: isEmpty(before) ? "(vacío)" : before, after: isEmpty(after) ? "(vacío)" : after,
            first: firstOut, estadoTxt, authBy, n: cnt, obs,
            multi: !hasDetails && !(r.rowCount === 1 && r.columnCount === 1) });
          ui(sheet.name + " " + cell + ": " + (isEmpty(before) ? "(vacío)" : before) + " → " +
             (isEmpty(after) ? "(vacío)" : after) + " [cambio " + cnt + ", " +
             ({ 1: "verde", 2: "amarillo", 3: "rojo" })[code] + "]" + (authBy ? " autorizó " + authBy : ""));
        }
      }
      if (changedState) {
        r.getOffsetRange(0, COL_S).values = sR[idx].values;
        r.getOffsetRange(0, COL_T).values = tR[idx].values;
        r.getOffsetRange(0, COL_C).values = cR[idx].values;
      }
    });

    if (logRows.length) await writeLog(ctx, logRows);
    await ctx.sync();
  });

  if (pending.length) await resolvePending(pending);
}

async function resolvePending(pending) {
  const kindsRoles = { ROL: [OWNER_ROLE], BLOQ: UNLOCK_ROLES };
  const motivoDe = res => res.failed ? "contraseña incorrecta" : res.timeout ? "sin respuesta" :
    res.error ? "no se pudo abrir la ventana: " + res.error : "cancelado";

  for (const kind of ["ROL", "BLOQ"]) {
    const list = pending.filter(p => p.needs.includes(kind) && !p.failed);
    if (!list.length) continue;
    ui((kind === "BLOQ" ? "Celda bloqueada por más de " + MAX_CHANGES + " cambios: " : "Edición de otro puesto: ") +
       list.map(p => p.cell).join(", ") + ". Se pide contraseña.");
    const res = await askAuthorization(kind, kindsRoles[kind], list);
    list.forEach(p => {
      if (res.ok) { p.by = res.user; }
      else { p.failed = true; p.reason = (kind === "BLOQ" ? "BLOQUEADA: " : "NO AUTORIZADO: ") + motivoDe(res); }
    });
  }

  const failed = pending.filter(p => p.failed);
  const okList = pending.filter(p => !p.failed);

  if (failed.length) {
    ui("Cambio rechazado: " + failed.map(p => p.cell).join(", ") + ". Se restauró el valor anterior.", "err");
    const nowSerial = toSerial(Date.now());
    const items = failed.map(p => ({
      date: Math.floor(nowSerial), time: nowSerial - Math.floor(nowSerial),
      user: sessionName(), sheet: p.sheetName, cell: p.cell,
      before: isEmpty(p.before) ? "(vacío)" : p.before, after: isEmpty(p.after) ? "(vacío)" : p.after,
      first: "", estadoTxt: p.reason, authBy: "", n: p.cnt, obs: "Intento rechazado", multi: false
    }));
    await Excel.run(async ctx => { await writeLog(ctx, items); await ctx.sync(); });
  }

  if (okList.length) {
    await Excel.run(async ctx => {
      const bySheet = {};
      okList.forEach(p => { (bySheet[p.sheetId] = bySheet[p.sheetId] || []).push(p); });
      for (const id of Object.keys(bySheet)) {
        const sh = ctx.workbook.worksheets.getItem(id);
        bySheet[id].forEach(p => {
          const key = p.sheetId + "|" + p.row0 + "," + p.col0;
          p.needs.forEach(k => grants.set(key + "|" + k, { by: p.by, exp: Date.now() + GRANT_MS }));
          sh.getRangeByIndexes(p.row0, p.col0, 1, 1).values = [[isEmpty(p.after) ? "" : safe(p.after)]];
        });
      }
      await ctx.sync();
    });
  }
}

async function writeLog(ctx, items) {
  let log = ctx.workbook.worksheets.getItemOrNullObject(LOG_SHEET);
  await ctx.sync();
  if (log.isNullObject) {
    log = ctx.workbook.worksheets.add(LOG_SHEET);
    log.getRange("A1:M1").values = [["Fecha", "Hora", "Usuario", "Hoja", "Celda", "Valor anterior",
      "Valor nuevo", "Fecha y hora inicial", "Tiempo transcurrido (min)", "Estado", "Autorizado por",
      "N.º de cambio", "Observación"]];
    log.getRange("A1:M1").format.font.bold = true;
    log.freezePanes.freezeRows(1);
    await ctx.sync();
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
      '=IF(OR(H' + r + '="",J' + r + '="REGISTRO INICIAL"),"",(A' + r + '+B' + r + '-H' + r + ')*1440)',
      it.estadoTxt ||
        '=IF(I' + r + '="","SIN CAMBIOS",IF(I' + r + '<=3,"CAMBIOS",IF(I' + r + '<=5,"POSIBLE CAMBIO","SIN CAMBIOS")))',
      it.authBy || "", it.n, it.obs || ""
    ];
  });
  const target = log.getRange("A" + start + ":M" + (start + rows.length - 1));
  target.formulas = rows;
  target.numberFormat = rows.map(() => ["dd/mm/yyyy", "hh:mm:ss", "General", "@", "General",
    "General", "General", "dd/mm/yyyy hh:mm:ss", "0.00", "General", "General", "0", "General"]);
}

// ---------- Eventos de hoja y preparación manual ----------
async function onActivated(args) {
  queue = queue.then(async () => {
    await Excel.run(async ctx => {
      const sheet = ctx.workbook.worksheets.getItem(args.worksheetId);
      sheet.load("name,id");
      await ctx.sync();
      if (WATCH[sheet.name] && await ensureSetup(ctx, sheet, false)) estado("Vigilando: " + sheet.name, "ok");
    });
  }).catch(e => ui("Error al activar hoja: " + e.message, "err"));
}

async function prepareActive() {
  await Excel.run(async ctx => {
    const sheet = ctx.workbook.worksheets.getActiveWorksheet();
    sheet.load("name,id");
    await ctx.sync();
    if (!WATCH[sheet.name]) { ui("La hoja activa (" + sheet.name + ") no está en la lista de hojas vigiladas.", "err"); return; }
    readySheets.delete(sheet.id);
    unsupported.delete(sheet.id);
    if (await ensureSetup(ctx, sheet, true)) ui("Semáforo y contadores reiniciados en " + sheet.name);
  });
}

// ---------- Panel ----------
function renderPanel() {
  const first = $("seccionInicial"), login = $("seccionSesion"), admin = $("seccionAdmin");
  if (!first) return;
  const enabled = accessEnabled();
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
      if (WATCH[active.name]) await ensureSetup(ctx, active, false);
    });
    await refreshUsers();
    if (session && !usersCache.list.some(u => u.name === session.name)) { session = null; saveSession(); }
    renderPanel();
  } catch (e) {
    estado("No se pudo iniciar: " + e.message, "err");
  }
});
