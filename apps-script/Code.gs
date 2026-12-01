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

const COLUMNAS_CONFIRMACIONES = ["Fecha", "Nombre", "Apellido", "Asiste", "Teléfono", "WhatsApp", "Menú", "Mensaje", "Confirmó junto con"];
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
  return json_({ ok: true });
}

/** POST con JSON (Content-Type text/plain) */
function doPost(e) {
  try {
    const datos = JSON.parse(e.postData.contents);
    if (datos.tipo === "confirmacion") return json_(guardarConfirmacion_(datos));
    if (datos.tipo === "regalo") return json_(guardarRegalo_(datos));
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
  const principal = limpiar_(personas[0].nombre) + " " + limpiar_(personas[0].apellido);
  const ahora = new Date();

  personas.forEach((p, i) => {
    const tel = String(p.telefono || "").replace(/\D/g, "").slice(0, 15);
    const menu = limpiar_(p.menu || (i === 0 ? (d.restricciones || d.menu) : "") || "Sin restricciones");
    hoja.appendRow([ahora, limpiar_(p.nombre), limpiar_(p.apellido), p.asiste === "Sí" ? "Sí" : "No",
                    tel ? "'" + formatearTel_(tel) : "", "", menu,
                    i === 0 ? limpiar_(d.mensaje) : "", i === 0 ? "" : principal.trim()]);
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
