/**
 * Boda Cami & Ricky · Backend en Google Apps Script
 *
 * Recibe las confirmaciones de asistencia y los comprobantes de regalos
 * desde la página, y devuelve el total del fondo común.
 *
 * Se instala dentro de la planilla "Lista de Invitados - Casamiento"
 * (Extensiones > Apps Script). Ver LEEME.md.
 */

const HOJA_CONFIRMACIONES = "Confirmaciones";
const HOJA_REGALOS = "Regalos";
const HOJA_CATALOGO = "Catálogo";
const CARPETA_COMPROBANTES = "Comprobantes Boda Cami y Ricky";

const COLUMNAS_CONFIRMACIONES = ["Fecha", "Nombre", "Apellido", "Asiste", "Teléfono", "WhatsApp", "Menú", "Mensaje", "Confirmó junto con", "Código"];
const HOJA_FIRMAS = "Libro de firmas";
const COLUMNAS_FIRMAS = ["Fecha", "Nombre", "Mensaje", "Estado", "Código"];
const HOJA_TRIVIA = "Trivia";
const COLUMNAS_TRIVIA = ["Fecha", "Nombre", "Puntos", "Segundos", "Código"];
const HOJA_VIAJES = "Viajes";
const COLUMNAS_VIAJES = ["Fecha", "Nombre", "Ofrece o busca", "Zona", "Lugares", "Nota", "WhatsApp (si lo quiso mostrar)", "Estado", "Código"];
// Las mesas se muestran desde esta fecha (en el buscador y en el perfil).
const MESAS_DESDE = new Date("2027-04-03T00:00:00-03:00");
// Clave del panel de los novios y clave de OneSignal: se cargan en
// Configuración del proyecto > Propiedades de la secuencia de comandos (CLAVE_PANEL, ONESIGNAL_APP_ID, ONESIGNAL_API_KEY).
const COLUMNAS_REGALOS = ["Fecha", "Nombre", "Moneda", "Monto", "Monto en pesos", "Estado", "Comprobante", "Mensaje", "Regalo", "Tipo"];
// Pestaña "Catálogo": Categoría | Producto | Precio | Foto (link) | Visible

/** GET ?accion=fondo → { ok, recaudado } (suma de "Monto en pesos" de los regalos aprobados)
 *  GET ?accion=catalogo → { ok, recaudado, productos: [{categoria, producto, precio, foto, aprobado, reservado}] } */
function doGet(e) {
  const accion = (e && e.parameter && e.parameter.accion) || "";
  if (accion === "fondo") {
    return json_({ ok: true, recaudado: totalAprobado_() });
  }
  if (accion === "mesa") {
    return json_(buscarMesa_(String(e.parameter.q || ""), String(e.parameter.id || "")));
  }
  if (accion === "catalogo") {
    return json_({ ok: true, recaudado: totalAprobado_(), productos: catalogo_() });
  }
  if (accion === "perfil") return json_(perfil_(String(e.parameter.i || "")));
  if (accion === "firmas") return json_({ ok: true, firmas: firmasAprobadas_() });
  if (accion === "trivia") return json_({ ok: true, ranking: rankingTrivia_() });
  if (accion === "viajes") return json_({ ok: true, viajes: viajesVisibles_() });
  if (accion === "panel") return json_(panel_(String(e.parameter.clave || "")));
  return json_({ ok: true });
}

/** POST con JSON (Content-Type text/plain) */
function doPost(e) {
  try {
    const datos = JSON.parse(e.postData.contents);
    if (datos.tipo === "confirmacion") return json_(guardarConfirmacion_(datos));
    if (datos.tipo === "regalo") return json_(guardarRegalo_(datos));
    if (datos.tipo === "firma") return json_(guardarFirma_(datos));
    if (datos.tipo === "trivia") return json_(guardarTrivia_(datos));
    if (datos.tipo === "viaje") return json_(guardarViaje_(datos));
    if (datos.tipo === "aviso") return json_(enviarAviso_(datos));
    return json_({ ok: false, error: "Tipo desconocido" });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

function guardarConfirmacion_(d) {
  // Formato nuevo: d.personas = [{nombre, apellido, telefono, asiste}]
  // Formato anterior (por compatibilidad): d.nombre, d.asiste, d.acompanantes, d.menu
  let personas = Array.isArray(d.personas) ? d.personas : [];
  if (!personas.length && d.nombre) {
    personas = [{ nombre: d.nombre, apellido: "", telefono: "", asiste: d.asiste }];
  }
  personas = personas.filter(p => p && p.nombre && p.asiste).slice(0, 10);
  if (!personas.length) return { ok: false, error: "Faltan datos" };

  const hoja = hoja_(HOJA_CONFIRMACIONES, COLUMNAS_CONFIRMACIONES);
  asegurarEncabezado_(hoja, COLUMNAS_CONFIRMACIONES);
  asegurarColumnas_(hoja, COLUMNAS_CONFIRMACIONES);
  const principal = limpiar_(personas[0].nombre) + " " + limpiar_(personas[0].apellido);
  const ahora = new Date();

  personas.forEach((p, i) => {
    const tel = String(p.telefono || "").replace(/\D/g, "").slice(0, 15);
    const menu = limpiar_(p.menu || (i === 0 ? (d.restricciones || d.menu) : "") || "Sin restricciones");
    hoja.appendRow([ahora, limpiar_(p.nombre), limpiar_(p.apellido), p.asiste === "Sí" ? "Sí" : "No",
                    tel ? "'" + formatearTel_(tel) : "", "", menu,
                    i === 0 ? limpiar_(d.mensaje) : "", i === 0 ? "" : principal.trim(), limpiar_(d.codigo || "")]);
    if (tel) {
      // Link al chat de WhatsApp con un mensaje que usa el nombre de la persona.
      // Se guarda como enlace (no como fórmula) para que funcione con cualquier configuración regional.
      const nombre = String(p.nombre || "").trim();
      const texto = "Hola " + nombre + ", te escribimos Cami y Ricky por el casamiento.";
      const url = "https://wa.me/" + tel + "?text=" + encodeURIComponent(texto);
      const etiqueta = "Escribir a " + nombre;
      const link = SpreadsheetApp.newRichTextValue().setText(etiqueta).setLinkUrl(url).build();
      const colWa = COLUMNAS_CONFIRMACIONES.indexOf("WhatsApp") + 1;
      hoja.getRange(hoja.getLastRow(), colWa).setRichTextValue(link);
    }
  });
  return { ok: true };
}

/** Muestra el teléfono en formato local: 5491123456789 → 11 2345-6789. Otros países: +61 412345678. */
function formatearTel_(tel) {
  if (tel.indexOf("549") === 0 && tel.length === 13) {
    const d = tel.slice(3);
    if (d.indexOf("11") === 0) return "11 " + d.slice(2, 6) + "-" + d.slice(6);
    return d.slice(0, 3) + " " + d.slice(3, 6) + "-" + d.slice(6);
  }
  return "+" + tel;
}

/** Si la hoja tiene el encabezado viejo y todavía no tiene datos, lo actualiza. */
function asegurarEncabezado_(hoja, columnas) {
  const actual = hoja.getRange(1, 1, 1, columnas.length).getValues()[0];
  const igual = columnas.every((c, i) => actual[i] === c);
  if (!igual && hoja.getLastRow() <= 1) {
    hoja.getRange(1, 1, 1, columnas.length).setValues([columnas]).setFontWeight("bold");
  }
}

function guardarRegalo_(d) {
  const monto = Number(d.monto);
  if (!d.nombre || !(monto > 0) || !d.archivo || !d.archivo.base64) return { ok: false, error: "Faltan datos" };

  const bytes = Utilities.base64Decode(d.archivo.base64);
  if (bytes.length > 5 * 1024 * 1024) return { ok: false, error: "Archivo muy grande" };

  const nombreArchivo = Utilities.formatDate(new Date(), "America/Argentina/Buenos_Aires", "yyyy-MM-dd HHmm")
    + " - " + limpiar_(d.nombre) + " - " + (d.archivo.nombre || "comprobante");
  const blob = Utilities.newBlob(bytes, d.archivo.tipo || "application/octet-stream", nombreArchivo);
  const archivo = carpeta_().createFile(blob);

  const moneda = d.moneda === "USD" ? "USD" : "ARS";
  const producto = limpiar_(d.producto);
  const tipo = !producto ? "Aporte libre" : (d.modo === "total" ? "Completo" : "Parcial");
  const hoja = hoja_(HOJA_REGALOS, COLUMNAS_REGALOS);
  asegurarColumnas_(hoja, COLUMNAS_REGALOS);
  // En pesos se completa solo. En dólares, completar "Monto en pesos" a mano con la cotización.
  hoja.appendRow([new Date(), limpiar_(d.nombre), moneda, monto, moneda === "ARS" ? monto : "",
                  "Pendiente", archivo.getUrl(), limpiar_(d.mensaje), producto || "Aporte libre", tipo]);
  return { ok: true };
}

/**
 * Productos visibles del catálogo con lo ya aprobado para cada uno.
 * - Los que llegaron al 100% aprobado no se devuelven (desaparecen de la página).
 * - "reservado": alguien mandó el comprobante para regalarlo completo (o lo pendiente completa el precio)
 *   y todavía no lo aprobaron. Los rechazados no cuentan.
 */
function catalogo_() {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  const hojaCat = libro.getSheetByName(HOJA_CATALOGO);
  if (!hojaCat) return [];
  const filas = hojaCat.getDataRange().getValues().slice(1);

  const regalos = hoja_(HOJA_REGALOS, COLUMNAS_REGALOS).getDataRange().getValues().slice(1);
  const iMonto = COLUMNAS_REGALOS.indexOf("Monto en pesos"), iEstado = COLUMNAS_REGALOS.indexOf("Estado");
  const iRegalo = COLUMNAS_REGALOS.indexOf("Regalo"), iTipo = COLUMNAS_REGALOS.indexOf("Tipo");
  const clave = t => String(t || "").trim().toLowerCase();
  const suma = {};
  regalos.forEach(r => {
    const k = clave(r[iRegalo]); if (!k) return;
    const estado = clave(r[iEstado]);
    const s = suma[k] || (suma[k] = { aprobado: 0, pendiente: 0, completoPendiente: false });
    if (estado === "aprobado") s.aprobado += Number(r[iMonto]) || 0;
    if (estado === "pendiente") {
      s.pendiente += Number(r[iMonto]) || 0;
      if (clave(r[iTipo]) === "completo") s.completoPendiente = true;
    }
  });

  const productos = [];
  filas.forEach(f => {
    const producto = String(f[1] || "").trim(), precio = Number(f[2]) || 0;
    if (!producto || !(precio > 0) || clave(f[4]) === "no") return;
    const s = suma[clave(producto)] || { aprobado: 0, pendiente: 0, completoPendiente: false };
    if (s.aprobado >= precio) return;
    productos.push({ categoria: String(f[0] || "Otros").trim(), producto, precio, foto: String(f[3] || "").trim(),
                     aprobado: s.aprobado, reservado: s.completoPendiente || s.aprobado + s.pendiente >= precio });
  });
  return productos;
}

/**
 * Busca la mesa de un invitado (hoja Invitados: B Apellido, C Nombre, I Confirmación, L Mesa).
 * - ?accion=mesa&q=Belén → si hay una sola coincidencia devuelve su mesa; si hay varias, las opciones para elegir.
 * - ?accion=mesa&id=... → la mesa de la opción elegida.
 * Nunca devuelve la lista completa: solo la mesa de esa persona y quiénes la comparten.
 */
function buscarMesa_(q, id) {
  if (new Date() < MESAS_DESDE) return { ok: true, estado: "aun_no" };
  const norm = t => String(t || "").normalize("NFD").replace(/[̀-ͯ]/g, "").toLowerCase().replace(/[^a-z0-9ñ ]/g, " ").trim();
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Invitados");
  if (!hoja) return { ok: true, estado: "no" };
  const filas = hoja.getDataRange().getValues()
    .map((f, i) => ({ f: f, fila: i + 1 }))
    .slice(1)
    .filter(x => String(x.f[2] || "").trim() && String(x.f[8] || "").trim() !== "No asiste");
  const apellido = a => /^\(/.test(String(a || "").trim()) ? "" : String(a || "").trim();
  const completo = x => (String(x.f[2]).trim() + " " + apellido(x.f[1])).trim();
  // Código de cada opción: fila + huella del nombre, para que no se puedan recorrer las filas una por una.
  const codigo = x => x.fila + "-" + Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, "mesas-cami-ricky|" + x.fila + "|" + completo(x))).slice(0, 10);

  const resultado = x => {
    const mesa = String(x.f[11]).trim();
    if (!mesa) return { ok: true, estado: "sin_mesa", nombre: String(x.f[2]).trim() };
    const companeros = filas.filter(y => y !== x && String(y.f[11]).trim() === mesa).map(completo);
    return { ok: true, estado: "ok", nombre: String(x.f[2]).trim(), mesa: mesa, companeros: companeros };
  };

  if (id) {
    const x = filas.find(y => codigo(y) === id);
    return x ? resultado(x) : { ok: true, estado: "no" };
  }

  const tokens = norm(q).split(/\s+/).filter(Boolean);
  if (!tokens.length || (tokens.length === 1 && tokens[0].length < 3)) return { ok: true, estado: "corto" };
  // Cada palabra buscada tiene que coincidir con una palabra del nombre o apellido (o ser su comienzo, desde 3 letras).
  const hallados = filas.filter(x => {
    const palabras = norm(x.f[2] + " " + apellido(x.f[1])).split(/\s+/);
    return tokens.every(t => palabras.some(p => p === t || (t.length >= 3 && p.indexOf(t) === 0)));
  });
  if (!hallados.length) return { ok: true, estado: "no" };
  if (hallados.length === 1) return resultado(hallados[0]);
  if (hallados.length > 10) return { ok: true, estado: "muchos" };
  return { ok: true, estado: "elegir", opciones: hallados.map(x => ({ id: codigo(x), nombre: completo(x) })) };
}

/** Agrega al encabezado las columnas nuevas que falten (sin tocar los datos). */
function asegurarColumnas_(hoja, columnas) {
  const actual = hoja.getRange(1, 1, 1, columnas.length).getValues()[0];
  columnas.forEach((c, i) => { if (!actual[i]) hoja.getRange(1, i + 1).setValue(c).setFontWeight("bold"); });
}

/** Suma "Monto en pesos" de las filas con Estado = "Aprobado". */
function totalAprobado_() {
  const hoja = hoja_(HOJA_REGALOS, COLUMNAS_REGALOS);
  const valores = hoja.getDataRange().getValues();
  const iMonto = COLUMNAS_REGALOS.indexOf("Monto en pesos");
  const iEstado = COLUMNAS_REGALOS.indexOf("Estado");
  let total = 0;
  for (let i = 1; i < valores.length; i++) {
    if (String(valores[i][iEstado]).trim().toLowerCase() === "aprobado") total += Number(valores[i][iMonto]) || 0;
  }
  return total;
}

/* ---------- auxiliares ---------- */

function hoja_(nombre, columnas) {
  const libro = SpreadsheetApp.getActiveSpreadsheet();
  let hoja = libro.getSheetByName(nombre);
  if (!hoja) {
    hoja = libro.insertSheet(nombre);
    hoja.appendRow(columnas);
    hoja.setFrozenRows(1);
    hoja.getRange(1, 1, 1, columnas.length).setFontWeight("bold");
    if (nombre === HOJA_REGALOS) {
      const regla = SpreadsheetApp.newDataValidation().requireValueInList(["Pendiente", "Aprobado", "Rechazado"], true).build();
      hoja.getRange(2, columnas.indexOf("Estado") + 1, 1000, 1).setDataValidation(regla);
    }
  }
  return hoja;
}

function carpeta_() {
  const it = DriveApp.getFoldersByName(CARPETA_COMPROBANTES);
  return it.hasNext() ? it.next() : DriveApp.createFolder(CARPETA_COMPROBANTES);
}

/** Evita que un texto se interprete como fórmula en la planilla. */
function limpiar_(v) {
  const s = String(v == null ? "" : v).slice(0, 1000).trim();
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}


/* =====================================================================
   PERFIL POR CÓDIGO (link personal de WhatsApp: ?i=CODIGO)
   Devuelve solo los datos de esa persona y de su grupo familiar.
   ===================================================================== */
function invitados_() {
  const hoja = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Invitados");
  if (!hoja) return [];
  const ap = a => /^\(/.test(String(a || "").trim()) ? "" : String(a || "").trim();
  return hoja.getDataRange().getValues().slice(1).map(f => ({
    nombre: String(f[2] || "").trim(), apellido: ap(f[1]), estado: String(f[8] || "").trim(),
    categoria: String(f[9] || "").trim(), menu: String(f[10] || "").trim(), mesa: String(f[11] || "").trim(),
    codigo: String(f[15] || "").trim(), grupo: String(f[16] || "").trim()
  })).filter(x => x.nombre);
}
function perfil_(codigo) {
  if (!/^[A-Za-z0-9]{6}$/.test(codigo)) return { ok: true, encontrado: false };
  const todos = invitados_();
  const yo = todos.find(x => x.codigo === codigo);
  if (!yo) return { ok: true, encontrado: false };
  const grupo = todos.filter(x => yo.grupo && x.grupo === yo.grupo);
  const codigosGrupo = grupo.map(x => x.codigo);
  // ¿Alguien del grupo ya confirmó desde la página?
  const conf = hoja_(HOJA_CONFIRMACIONES, COLUMNAS_CONFIRMACIONES).getDataRange().getValues();
  const iCod = COLUMNAS_CONFIRMACIONES.indexOf("Código");
  const respuestas = conf.slice(1).filter(f => codigosGrupo.indexOf(String(f[iCod] || "")) >= 0)
    .map(f => ({ nombre: String(f[1]), apellido: String(f[2]), asiste: String(f[3]), menu: String(f[6]) }));
  const mesasAbiertas = new Date() >= MESAS_DESDE;
  const conMesa = x => mesasAbiertas && x.mesa ? x.mesa : "";
  const companeros = conMesa(yo) ? todos.filter(x => x !== yo && x.mesa === yo.mesa && x.estado !== "No asiste")
    .map(x => (x.nombre + " " + x.apellido).trim()) : [];
  return {
    ok: true, encontrado: true,
    nombre: yo.nombre, apellido: yo.apellido, mesa: conMesa(yo), companeros: companeros,
    grupo: grupo.map(x => ({ nombre: x.nombre, apellido: x.apellido, yo: x === yo, chico: /menor|beb/i.test(x.categoria), mesa: conMesa(x) })),
    confirmo: respuestas.length > 0, respuestas: respuestas
  };
}

/* =====================================================================
   LIBRO DE FIRMAS (se publican solo las aprobadas)
   ===================================================================== */
function hojaConEstado_(nombre, columnas, opciones, porDefecto) {
  const hoja = hoja_(nombre, columnas);
  const col = columnas.indexOf("Estado") + 1;
  if (hoja.getRange(2, col).getDataValidation() == null) {
    hoja.getRange(2, col, 1000, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(opciones, true).build());
  }
  return hoja;
}
function guardarFirma_(d) {
  const nombre = limpiar_(d.nombre).slice(0, 60), mensaje = limpiar_(d.mensaje).slice(0, 600);
  if (!nombre || !mensaje) return { ok: false, error: "Faltan datos" };
  hojaConEstado_(HOJA_FIRMAS, COLUMNAS_FIRMAS, ["Pendiente", "Aprobado", "Rechazado"])
    .appendRow([new Date(), nombre, mensaje, "Pendiente", limpiar_(d.codigo || "")]);
  return { ok: true };
}
function firmasAprobadas_() {
  const v = hoja_(HOJA_FIRMAS, COLUMNAS_FIRMAS).getDataRange().getValues().slice(1);
  return v.filter(f => String(f[3]).trim().toLowerCase() === "aprobado")
    .map(f => ({ nombre: String(f[1]), mensaje: String(f[2]), fecha: f[0] instanceof Date ? f[0].toISOString() : "" }))
    .reverse();
}

/* =====================================================================
   TRIVIA (queda el mejor intento de cada persona)
   ===================================================================== */
function guardarTrivia_(d) {
  const puntos = Math.max(0, Math.min(10, Math.round(Number(d.puntos) || 0)));
  const segundos = Math.max(0, Math.round(Number(d.segundos) || 0));
  const nombre = limpiar_(d.nombre).slice(0, 60), codigo = limpiar_(d.codigo || "");
  if (!nombre) return { ok: false, error: "Falta el nombre" };
  const hoja = hoja_(HOJA_TRIVIA, COLUMNAS_TRIVIA);
  const v = hoja.getDataRange().getValues();
  const clave = codigo || nombre;
  for (let i = 1; i < v.length; i++) {
    if ((String(v[i][4]) || String(v[i][1])) === clave) {
      const mejor = puntos > v[i][2] || (puntos === v[i][2] && segundos < v[i][3]);
      if (mejor) hoja.getRange(i + 1, 1, 1, 5).setValues([[new Date(), nombre, puntos, segundos, codigo]]);
      return { ok: true };
    }
  }
  hoja.appendRow([new Date(), nombre, puntos, segundos, codigo]);
  return { ok: true };
}
function rankingTrivia_() {
  return hoja_(HOJA_TRIVIA, COLUMNAS_TRIVIA).getDataRange().getValues().slice(1)
    .map(f => ({ nombre: String(f[1]), puntos: Number(f[2]) || 0, segundos: Number(f[3]) || 0 }))
    .sort((a, b) => b.puntos - a.puntos || a.segundos - b.segundos).slice(0, 10);
}

/* =====================================================================
   ¿COMPARTIMOS VIAJE? (el WhatsApp se muestra solo si la persona lo eligió)
   ===================================================================== */
function guardarViaje_(d) {
  const tipo = d.tipoViaje === "Ofrece" ? "Ofrece" : "Busca";
  const nombre = limpiar_(d.nombre).slice(0, 60), zona = limpiar_(d.zona).slice(0, 80);
  if (!nombre || !zona) return { ok: false, error: "Faltan datos" };
  const tel = d.mostrarWhatsapp ? String(d.telefono || "").replace(/\D/g, "").slice(0, 15) : "";
  hojaConEstado_(HOJA_VIAJES, COLUMNAS_VIAJES, ["Visible", "Oculto"])
    .appendRow([new Date(), nombre, tipo, zona, Math.max(0, Math.min(8, Number(d.lugares) || 0)), limpiar_(d.nota).slice(0, 200),
                tel ? "'" + tel : "", "Visible", limpiar_(d.codigo || "")]);
  return { ok: true };
}
function viajesVisibles_() {
  return hoja_(HOJA_VIAJES, COLUMNAS_VIAJES).getDataRange().getValues().slice(1)
    .filter(f => String(f[7]).trim() !== "Oculto")
    .map(f => ({ nombre: String(f[1]).split(" ")[0], tipo: String(f[2]), zona: String(f[3]), lugares: Number(f[4]) || 0,
                 nota: String(f[5]), whatsapp: String(f[6]).replace(/\D/g, "") }))
    .reverse();
}

/* =====================================================================
   PANEL DE LOS NOVIOS (pide la clave guardada en CLAVE_PANEL)
   ===================================================================== */
function claveOk_(clave) {
  const real = PropertiesService.getScriptProperties().getProperty("CLAVE_PANEL");
  return !!real && clave === real;
}
function panel_(clave) {
  if (!claveOk_(clave)) return { ok: false, error: "clave" };
  const conf = hoja_(HOJA_CONFIRMACIONES, COLUMNAS_CONFIRMACIONES).getDataRange().getValues().slice(1);
  const si = conf.filter(f => String(f[3]) === "Sí");
  const menus = {};
  si.forEach(f => { const m = String(f[6] || "Sin restricciones"); menus[m] = (menus[m] || 0) + 1; });
  const firmas = hoja_(HOJA_FIRMAS, COLUMNAS_FIRMAS).getDataRange().getValues().slice(1);
  const regalos = hoja_(HOJA_REGALOS, COLUMNAS_REGALOS).getDataRange().getValues().slice(1);
  const iEst = COLUMNAS_REGALOS.indexOf("Estado");
  const todos = invitados_();
  const activos = todos.filter(x => x.estado !== "No asiste");
  return {
    ok: true,
    respuestas: conf.length, asisten: si.length, noAsisten: conf.length - si.length, menus: menus,
    ultimas: conf.slice(-8).reverse().map(f => ({ nombre: (String(f[1]) + " " + String(f[2])).trim(), asiste: String(f[3]), menu: String(f[6]) })),
    firmasPendientes: firmas.filter(f => String(f[3]) === "Pendiente").length, firmasAprobadas: firmas.filter(f => String(f[3]) === "Aprobado").length,
    regalosPendientes: regalos.filter(f => String(f[iEst]).trim() === "Pendiente").length,
    recaudado: totalAprobado_(), trivia: rankingTrivia_().slice(0, 5), viajes: viajesVisibles_().length,
    lista: activos.length, conMesa: activos.filter(x => x.mesa).length,
    avisos: !!PropertiesService.getScriptProperties().getProperty("ONESIGNAL_API_KEY")
  };
}

/* =====================================================================
   AVISOS (notificaciones de la app, por OneSignal)
   ===================================================================== */
function enviarAviso_(d) {
  if (!claveOk_(String(d.clave || ""))) return { ok: false, error: "clave" };
  return mandarAviso_(String(d.titulo || "").slice(0, 60), String(d.texto || "").slice(0, 180), String(d.url || ""), "");
}
function mandarAviso_(titulo, texto, url, cuando) {
  const props = PropertiesService.getScriptProperties();
  const appId = props.getProperty("ONESIGNAL_APP_ID"), key = props.getProperty("ONESIGNAL_API_KEY");
  if (!appId || !key) return { ok: false, error: "Faltan las claves de OneSignal" };
  if (!titulo || !texto) return { ok: false, error: "Faltan título o texto" };
  const cuerpo = { app_id: appId, included_segments: ["Total Subscriptions"], headings: { en: titulo, es: titulo }, contents: { en: texto, es: texto },
                   url: url || "https://camiyricky.vercel.app" };
  if (cuando) cuerpo.send_after = cuando;
  const r = UrlFetchApp.fetch("https://api.onesignal.com/notifications", {
    method: "post", contentType: "application/json", muteHttpExceptions: true,
    headers: { Authorization: "Key " + key }, payload: JSON.stringify(cuerpo)
  });
  let cuerpoResp = {};
  try { cuerpoResp = JSON.parse(r.getContentText()); } catch (e) {}
  const sinSuscriptos = (cuerpoResp.errors || []).some(x => /not subscribed/i.test(String(x)));
  return { ok: r.getResponseCode() < 300 && !cuerpoResp.errors, sinSuscriptos: sinSuscriptos, respuesta: r.getContentText().slice(0, 300) };
}


/* =====================================================================
   AVISOS PROGRAMADOS (mismo tono que los mensajes de WhatsApp)
   Una vez cargadas las claves de OneSignal, ejecutar programarAvisos()
   una sola vez desde el editor: deja todos los avisos agendados.
   ===================================================================== */
const AVISOS = [
  ["2027-02-14T10:00-03:00", "¿Ya nos confirmaste? 👀", "El 17 de febrero cierra la confirmación. Es un minuto y nos ayuda un montón 🤍", "#confirmar"],
  ["2027-02-17T10:00-03:00", "Se reveló el cronograma ⏳", "Ya podés ver cómo va a ser nuestro día, momento a momento 👇🏻", "#cronograma"],
  ["2027-03-17T10:00-03:00", "¡Falta un mes! 💍", "Te mostramos las fotos de nuestra preboda 📸🤍", "#preboda"],
  ["2027-04-03T10:00-03:00", "¡Ya falta nada! ⏳", "Ya están armadas las mesas. Entrá y fijate dónde te toca 🤍", "#mesas"],
  ["2027-04-10T10:00-03:00", "Falta una semana 🎶", "Escuchá las tres tandas de baile y llegá con los pasos practicados 💃🏻🕺🏻", "#musica"],
  ["2027-04-16T18:00-03:00", "¡Mañana es el gran día! 💍", "Te esperamos a las 13 hs en Quinta Querandí. La ceremonia empieza a las 14 en punto 🤍", ""],
  ["2027-04-17T11:30-03:00", "¡Hoy nos casamos! 🤍", "Salí con tiempo: la recepción arranca a las 13 hs. Cómo llegar 👇🏻", "#ubicacion"],
  ["2027-04-17T13:55-03:00", "En 5 minutos empieza la ceremonia", "Te pedimos el celu en silencio para vivirlo juntos 🙏🏻🤍", "#cronograma"],
  ["2027-04-17T15:30-03:00", "Misiones de fotos activadas 📸", "Cumplilas y subí tus fotos al álbum. ¡Queremos verlo todo!", "#fotos"],
  ["2027-04-17T17:00-03:00", "¡Arranca el baile! 💃🏻", "Primera tanda: Rebobinando, años 80 y 90 🪩", "#musica"],
  ["2027-04-17T18:00-03:00", "Segunda tanda 🎶", "Dosmil y pico: ¡todos a la pista!", "#musica"],
  ["2027-04-17T19:00-03:00", "La última y nos vamos 🔥", "Tercera tanda, de 2010 a hoy. ¡Con todo!", "#musica"],
  ["2027-04-17T19:30-03:00", "Brindis final 🥂", "Vení a la pista, que brindamos todos juntos 🤍", "#cronograma"],
  ["2027-04-17T20:30-03:00", "¡Gracias por ser parte de nuestro día! 🤍", "Fue un día soñado y fue así porque estuviste. Los queremos, Cami y Ricky", ""],
  ["2027-04-18T11:00-03:00", "¿Sacaste fotos o videos? 📸", "Subilos al álbum compartido así los vemos todos 👇🏻", "#fotos"]
];
/* OneSignal no deja programar avisos mientras nadie se suscribió, así que
   la planilla los revisa sola cada 5 minutos y manda los que ya tocan.
   Ejecutar instalarAvisos() UNA sola vez desde el editor. */
function instalarAvisos() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === "revisarAvisos").forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger("revisarAvisos").timeBased().everyMinutes(5).create();
  Logger.log("Listo: los avisos salen solos en su fecha y hora (" + AVISOS.length + " en total).");
}
function revisarAvisos() {
  const props = PropertiesService.getScriptProperties();
  const enviados = JSON.parse(props.getProperty("AVISOS_ENVIADOS") || "[]");
  const ahora = Date.now();
  AVISOS.forEach((a, i) => {
    const cuando = new Date(a[0]).getTime();
    if (enviados.indexOf(a[0]) >= 0 || cuando > ahora) return;
    // Si se pasó por más de 6 horas (por ejemplo, porque nadie estaba suscripto), no se manda tarde.
    if (ahora - cuando > 6 * 3600 * 1000) { enviados.push(a[0]); return; }
    const r = mandarAviso_(a[1], a[2], "https://camiyricky.vercel.app/" + a[3], "");
    if (r.ok || r.sinSuscriptos) enviados.push(a[0]);
    Logger.log(a[1] + " → " + JSON.stringify(r));
  });
  props.setProperty("AVISOS_ENVIADOS", JSON.stringify(enviados));
}
/* Para probar: manda un aviso ya mismo a todos los que activaron los avisos. */
function avisoDePrueba() {
  Logger.log(JSON.stringify(mandarAviso_("Prueba 🤍", "Si te llegó esto, los avisos funcionan. Los queremos, Cami y Ricky", "https://camiyricky.vercel.app", "")));
}
