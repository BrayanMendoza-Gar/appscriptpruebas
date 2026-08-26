function normalizarTexto_(valor) {
  return String(valor == null ? "" : valor)
    .trim()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/\s+/g, " ")
    .toLowerCase();
}

function normalizarEmail_(valor) {
  return normalizarTexto_(valor).replace(/\s/g, "");
}

function normalizarRegion_(valor) {
  return normalizarTexto_(valor).toUpperCase();
}

function escaparHtml_(valor) {
  return String(valor == null ? "" : valor)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#039;");
}

function obtenerLibro_() {
  var propiedades = PropertiesService.getScriptProperties();
  var spreadsheetId = propiedades.getProperty(
    STOCK_CONFIG.SPREADSHEET_PROPERTY
  ) || STOCK_CONFIG.SPREADSHEET_ID;

  if (spreadsheetId) {
    return SpreadsheetApp.openById(spreadsheetId);
  }

  var libroActivo = SpreadsheetApp.getActiveSpreadsheet();
  if (libroActivo) {
    propiedades.setProperty(
      STOCK_CONFIG.SPREADSHEET_PROPERTY,
      libroActivo.getId()
    );
    return libroActivo;
  }

  throw new Error(
    "No se encontró la hoja de cálculo. Ejecuta configurarSistema() desde el proyecto vinculado a la hoja."
  );
}

function obtenerLibroDesdeReferencia_(referencia) {
  var texto = String(referencia || "").trim();
  var coincidencia = texto.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]+)/);
  var spreadsheetId = coincidencia ? coincidencia[1] : texto;
  if (!spreadsheetId) {
    throw new Error("Debes proporcionar la URL o el ID de la hoja de cálculo.");
  }

  var libro = SpreadsheetApp.openById(spreadsheetId);
  PropertiesService.getScriptProperties().setProperty(
    STOCK_CONFIG.SPREADSHEET_PROPERTY,
    libro.getId()
  );
  return libro;
}

function obtenerHoja_(libro, nombre, crearSiFalta) {
  var hoja = libro.getSheetByName(nombre);
  if (!hoja && crearSiFalta) {
    hoja = libro.insertSheet(nombre);
  }
  if (!hoja) {
    throw new Error('No existe la pestaña "' + nombre + '".');
  }
  return hoja;
}

function construirMapaEncabezados_(hoja) {
  var ultimaColumna = Math.max(hoja.getLastColumn(), 1);
  var encabezados = hoja.getRange(1, 1, 1, ultimaColumna).getDisplayValues()[0];
  var mapa = {};

  encabezados.forEach(function (encabezado, indice) {
    var llave = normalizarTexto_(encabezado);
    if (llave && !mapa[llave]) {
      mapa[llave] = indice + 1;
    }
  });

  return mapa;
}

function buscarColumna_(mapa, nombres, obligatoria) {
  var opciones = Array.isArray(nombres) ? nombres : [nombres];
  for (var i = 0; i < opciones.length; i += 1) {
    var columna = mapa[normalizarTexto_(opciones[i])];
    if (columna) {
      return columna;
    }
  }

  if (obligatoria) {
    throw new Error(
      'No se encontró la columna "' + opciones[0] + '" en la hoja.'
    );
  }
  return 0;
}

function asegurarEncabezados_(hoja, encabezados) {
  var mapa = construirMapaEncabezados_(hoja);
  var siguienteColumna = Math.max(hoja.getLastColumn(), 0) + 1;
  var agregados = [];

  encabezados.forEach(function (encabezado) {
    if (!mapa[normalizarTexto_(encabezado)]) {
      hoja.getRange(1, siguienteColumna).setValue(encabezado);
      mapa[normalizarTexto_(encabezado)] = siguienteColumna;
      agregados.push(encabezado);
      siguienteColumna += 1;
    }
  });

  return agregados;
}

function crearId_(prefijo) {
  var fecha = Utilities.formatDate(
    new Date(),
    Session.getScriptTimeZone(),
    "yyyyMMdd"
  );
  var aleatorio = Utilities.getUuid().replace(/-/g, "").slice(0, 12).toUpperCase();
  return prefijo + "-" + fecha + "-" + aleatorio;
}

function zonaHoraria_(libro) {
  return libro.getSpreadsheetTimeZone() || Session.getScriptTimeZone();
}

function serializarFecha_(valor, libro) {
  if (Object.prototype.toString.call(valor) === "[object Date]" && !isNaN(valor)) {
    return Utilities.formatDate(valor, zonaHoraria_(libro), "dd/MM/yyyy HH:mm:ss");
  }
  return String(valor == null ? "" : valor);
}

function valorPorColumna_(fila, columna) {
  return columna ? fila[columna - 1] : "";
}
