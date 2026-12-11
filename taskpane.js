/* Control de cambios – Laboratorio
 * Vigila las celdas de ingreso manual de las hojas diarias (nombre tipo "21-05-2026"),
 * pinta el semáforo con formato condicional y registra cada cambio en "Contrl. Cambios".
 *
 * Estado por hoja (oculto, en la misma hoja, filas 1003-1200):
 *   A1003        id de la hoja (detecta copias: una copia trae otro id y se reinicia sola)
 *   B1003        "CFv1" cuando las reglas de formato condicional ya existen
 *   fila + 1000  semáforo de cada celda vigilada: 1 verde, 2 amarillo, 3 rojo
 *   fila + 1100  fecha y hora del primer registro de cada celda (número de serie de Excel)
 */

// ---------- Configuración ----------
const LOG_SHEET = "Contrl. Cambios";
const DATE_SHEET = /^\d{2}-\d{2}-\d{4}/; // 21-05-2026, 22-05-2026 (2), ...
const MIN_RED = 3;      // 0 a 3 min  -> rojo
const MIN_YELLOW = 5;   // >3 a 5 min -> amarillo
const OFFSET_S = 1000;  // filas de desplazamiento del semáforo
const OFFSET_T = 1100;  // filas de desplazamiento de la hora inicial
const GUARD_ROW = 1003;
const HIDE_ROWS = "1003:1200";
const CF_FLAG = "CFv1";
const COLORS = { 1: "#92D050", 2: "#FFE066", 3: "#FF4D4D" };

const WATCHED = [
  "B5:C15", "F5:G15", "J5:K15", "O5:P15", "S5:T15", "W5:W15", "Y5:Y15", "AD5:AD15", "AF5:AG15",
  "A22:D33", "H22:M33", "R22:U33", "AA22:AD26", "AH22:AJ26", "AA31:AD34", "AH31:AJ34",
  "A39:D51", "H39:K51", "O39:R51", "W39:Z51",
  "A58:D65", "H58:J65", "N58:R65", "W58:Z65"
];

// ---------- Utilidades ----------
const cache = new Map();       // "idHoja|fila,col" -> último valor conocido
const readySheets = new Set(); // hojas ya preparadas en esta sesión
let queue = Promise.resolve();

function colName(i0) {
  let n = i0 + 1, s = "";
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}
function isEmpty(v) { return v === "" || v === null || v === undefined; }
function same(a, b) { return String(isEmpty(a) ? "" : a) === String(isEmpty(b) ? "" : b); }
function safe(v) { return typeof v === "string" && /^[=+\-@]/.test(v) ? "'" + v : v; }
function toSerial(ms) { // hora local del navegador -> número de serie de Excel
  return (ms - new Date(ms).getTimezoneOffset() * 60000) / 86400000 + 25569;
}
function minRow(address) {
  const rows = (address.split("!").pop().match(/\d+/g) || []).map(Number);
  return rows.length ? Math.min(...rows) : 0;
}
function getUser() { try { return localStorage.getItem("lab_usuario") || ""; } catch (e) { return ""; } }
function setUser(v) { try { localStorage.setItem("lab_usuario", v); } catch (e) { /* sin almacenamiento */ } }

function ui(msg, kind) {
  const ul = document.getElementById("registro");
  if (!ul) return;
  const li = document.createElement("li");
  if (kind === "err") li.className = "err";
  li.textContent = new Date().toLocaleTimeString() + " – " + msg;
  ul.insertBefore(li, ul.firstChild);
  while (ul.children.length > 60) ul.removeChild(ul.lastChild);
}
function estado(msg, cls) {
  const el = document.getElementById("estado");
  if (el) { el.textContent = msg; el.className = cls || ""; }
}

// ---------- Preparación de cada hoja ----------
async function ensureSetup(ctx, sheet, force) {
  if (!force && readySheets.has(sheet.id)) return;
  const guard = sheet.getRange("A" + GUARD_ROW + ":B" + GUARD_ROW);
  guard.load("values");
  await ctx.sync();
  const [gId, gCf] = guard.values[0];

  if (force || gId !== sheet.id) {
    // Hoja nueva o copia: se borra el estado heredado y se marca con el id propio.
    sheet.getRange("A" + GUARD_ROW + ":AM1200").clear(Excel.ClearApplyTo.contents);
    sheet.getRange("A" + GUARD_ROW + ":B" + GUARD_ROW).values = [[sheet.id, gCf || ""]];
    sheet.getRange(HIDE_ROWS).rowHidden = true;
    for (const a of WATCHED) cacheClear(sheet.id, a);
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

function cacheClear(id, addr) {
  for (const k of [...cache.keys()]) if (k.startsWith(id + "|")) cache.delete(k);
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
  const t = Date.now(); // se captura al recibir el evento
  queue = queue.then(() => processChange(args, t)).catch(e => ui("Error: " + e.message, "err"));
}

async function processChange(args, t) {
  if (args.changeType !== "RangeEdited") return;
  if (minRow(args.address) >= OFFSET_S) return; // escrituras propias en la zona oculta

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

    const isRemote = args.source === "Remote"; // otro usuario: su propio complemento lo registra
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
    const user = getUser() || "(sin usuario)";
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
          cache.set(key, after);
          if (isRemote || same(before, after)) continue;

          const cell = colName(col0) + (row0 + 1);
          const first = Number(tRanges[idx].values[i][j]) || 0;
          const curS = Number(sRanges[idx].values[i][j]) || 0;

          if (!first && isEmpty(before) && !isEmpty(after)) {
            // Primer registro: queda verde y se guarda la hora inicial.
            tRanges[idx].values[i][j] = nowSerial;
            sRanges[idx].values[i][j] = Math.max(curS, 1);
            changedState = true;
            ui(sheet.name + " " + cell + ": registro inicial");
            continue;
          }

          let code, firstOut, estadoTxt = null;
          if (first) {
            const minutes = (nowSerial - first) * 1440;
            code = minutes <= MIN_RED ? 3 : minutes <= MIN_YELLOW ? 2 : 1;
            firstOut = first;
          } else {
            // Había un valor que este complemento nunca vio ingresar.
            code = 2; firstOut = ""; estadoTxt = "SIN REGISTRO INICIAL";
          }
          sRanges[idx].values[i][j] = Math.max(curS, code); // el color nunca baja de gravedad
          changedState = true;
          logRows.push({
            date: Math.floor(nowSerial), time: nowSerial - Math.floor(nowSerial),
            user, sheet: sheet.name, cell,
            before: isEmpty(before) ? "(vacío)" : before,
            after: isEmpty(after) ? "(vacío)" : after,
            first: firstOut, estadoTxt,
            multi: !hasDetails && !(r.rowCount === 1 && r.columnCount === 1)
          });
          ui(sheet.name + " " + cell + ": " + (isEmpty(before) ? "(vacío)" : before) + " → " +
             (isEmpty(after) ? "(vacío)" : after) + " [" + ({ 1: "verde", 2: "amarillo", 3: "rojo" })[code] + "]");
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
}

async function writeLog(ctx, items) {
  let log = ctx.workbook.worksheets.getItemOrNullObject(LOG_SHEET);
  await ctx.sync();
  if (log.isNullObject) {
    log = ctx.workbook.worksheets.add(LOG_SHEET);
    log.getRange("A1:J1").values = [["Fecha", "Hora", "Usuario", "Hoja", "Celda", "Valor anterior",
      "Valor nuevo", "Fecha y hora inicial", "Tiempo transcurrido", "Estado "]];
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
      '=IF(H' + r + '="","",(A' + r + '+B' + r + '-H' + r + ')*1440)',
      it.estadoTxt ||
        '=IF(I' + r + '="","SIN CAMBIOS",IF(I' + r + '<=3,"CAMBIOS",IF(I' + r + '<=5,"POSIBLE CAMBIO","SIN CAMBIOS")))'
    ];
  });
  const target = log.getRange("A" + start + ":J" + (start + rows.length - 1));
  target.formulas = rows;
  target.numberFormat = rows.map(() => ["dd/mm/yyyy", "hh:mm:ss", "General", "@", "General",
    "General", "General", "dd/mm/yyyy hh:mm:ss", "0.00", "General"]);
}

// ---------- Eventos de hoja y arranque ----------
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

Office.onReady(async info => {
  if (info.host !== Office.HostType.Excel) return;

  const input = document.getElementById("usuario");
  if (input) input.value = getUser();
  const save = document.getElementById("guardarUsuario");
  if (save) save.onclick = () => { setUser(input.value.trim()); ui("Usuario guardado: " + input.value.trim()); refreshBanner(); };
  const prep = document.getElementById("preparar");
  if (prep) {
    prep.onclick = () => { document.getElementById("confirmar").style.display = "block"; };
    document.getElementById("confirmarNo").onclick = () => { document.getElementById("confirmar").style.display = "none"; };
    document.getElementById("confirmarSi").onclick = () => {
      document.getElementById("confirmar").style.display = "none";
      queue = queue.then(prepareActive).catch(e => ui("Error: " + e.message, "err"));
    };
  }

  try {
    // Con el runtime compartido, el complemento carga al abrir el libro sin abrir el panel.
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
      if (DATE_SHEET.test(active.name)) {
        await ensureSetup(ctx, active, false);
        estado("Vigilando: " + active.name, "ok");
      } else {
        estado("Activo. Abre una hoja diaria para vigilarla.");
      }
    });
    refreshBanner();
  } catch (e) {
    estado("No se pudo iniciar: " + e.message, "err");
  }
});

function refreshBanner() {
  if (!getUser()) estado("Falta el usuario: los cambios se registrarán como \"(sin usuario)\".", "err");
}
