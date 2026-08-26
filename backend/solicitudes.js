function alEnviarFormulario(evento) {
  if (!evento || !evento.range || !evento.source) {
    throw new Error(
      "alEnviarFormulario solo puede ejecutarse desde el activador del formulario."
    );
  }

  var bloqueo = LockService.getScriptLock();
  bloqueo.waitLock(30000);
  try {
    var libro = evento.source;
    PropertiesService.getScriptProperties().setProperty(
      STOCK_CONFIG.SPREADSHEET_PROPERTY,
      libro.getId()
    );
    var hoja = evento.range.getSheet();
    if (hoja.getName() !== STOCK_CONFIG.SHEETS.RESPONSES) return;

    asegurarEncabezados_(hoja, [
      STOCK_CONFIG.RESPONSE_HEADERS.REQUEST_ID,
      STOCK_CONFIG.RESPONSE_HEADERS.STATUS,
    ]);

    var mapa = construirMapaEncabezados_(hoja);
    var columnaId = buscarColumna_(
      mapa,
      STOCK_CONFIG.RESPONSE_HEADERS.REQUEST_ID,
      true
    );
    var columnaEstado = buscarColumna_(
      mapa,
      STOCK_CONFIG.RESPONSE_HEADERS.STATUS,
      true
    );
    var filaNumero = evento.range.getRow();
    var idExistente = hoja.getRange(filaNumero, columnaId).getValue();
    if (idExistente) return;

    var idSolicitud = crearId_("SOL");
    hoja.getRange(filaNumero, columnaId).setValue(idSolicitud);
    hoja
      .getRange(filaNumero, columnaEstado)
      .setValue(STOCK_CONFIG.INITIAL_STATE);
    SpreadsheetApp.flush();

    var solicitud = leerSolicitudPorFila_(libro, hoja, filaNumero);
    var notificacion = enviarNotificacion_(
      solicitud,
      STOCK_CONFIG.INITIAL_STATE,
      solicitud.correoSolicitante,
      ""
    );

    registrarHistorial_(libro, {
      idSolicitud: idSolicitud,
      estadoAnterior: "NUEVA",
      estadoActual: STOCK_CONFIG.INITIAL_STATE,
      correoSupervisor: "SISTEMA",
      correoSolicitante: solicitud.correoSolicitante,
      comentario: "Solicitud recibida desde Google Forms.",
      notificacion: notificacion,
    });
  } finally {
    bloqueo.releaseLock();
  }
}

function obtenerDatosIniciales() {
  var libro = obtenerLibro_();
  var sesion = obtenerSesionInterna_(libro);
  if (!sesion.autorizado) {
    return { sesion: sesion, solicitudes: [], historial: [] };
  }

  asegurarSistemaConfigurado_(libro);
  var solicitudesSincronizadas = sincronizarSolicitudesExistentes_(libro);

  var solicitudes = leerSolicitudes_(libro).filter(function (solicitud) {
    return sesion.regiones.indexOf(normalizarRegion_(solicitud.region)) !== -1;
  });
  var ids = {};
  solicitudes.forEach(function (solicitud) {
    ids[solicitud.id] = true;
  });

  return {
    sesion: sesion,
    solicitudes: solicitudes,
    solicitudesSincronizadas: solicitudesSincronizadas,
    historial: leerHistorial_(libro).filter(function (movimiento) {
      return Boolean(ids[movimiento.idSolicitud]);
    }),
  };
}

function sincronizarSolicitudesExistentes_(libro) {
  var bloqueo = LockService.getScriptLock();
  bloqueo.waitLock(30000);
  try {
    var sincronizadas = inicializarSolicitudesExistentes_(libro);
    SpreadsheetApp.flush();
    return sincronizadas;
  } finally {
    bloqueo.releaseLock();
  }
}

function cambiarEstadoSolicitud(idSolicitud, estadoNuevo, comentario) {
  var bloqueo = LockService.getScriptLock();
  bloqueo.waitLock(30000);
  try {
    var libro = obtenerLibro_();
    var sesion = obtenerSesionInterna_(libro);
    if (!sesion.autorizado) {
      throw new Error("No tienes autorización para modificar solicitudes.");
    }

    var estadoDestino = normalizarEstado_(estadoNuevo);
    var hoja = obtenerHoja_(libro, STOCK_CONFIG.SHEETS.RESPONSES, false);
    var ubicacion = localizarSolicitud_(libro, hoja, idSolicitud);
    if (!ubicacion) {
      throw new Error("No se encontró la solicitud seleccionada.");
    }

    var solicitud = ubicacion.solicitud;
    if (sesion.regiones.indexOf(normalizarRegion_(solicitud.region)) === -1) {
      throw new Error("La solicitud no pertenece a una de tus regiones.");
    }

    var estadoAnterior = normalizarEstado_(solicitud.estado);
    validarTransicion_(estadoAnterior, estadoDestino);
    var comentarioLimpio = limpiarComentarioParaEstado_(
      estadoDestino,
      comentario
    );
    hoja.getRange(ubicacion.fila, ubicacion.columnaEstado).setValue(estadoDestino);
    solicitud.estado = estadoDestino;
    SpreadsheetApp.flush();

    var notificacion = enviarNotificacion_(
      solicitud,
      estadoDestino,
      solicitud.correoSolicitante,
      comentarioLimpio
    );
    registrarHistorial_(libro, {
      idSolicitud: solicitud.id,
      estadoAnterior: estadoAnterior,
      estadoActual: estadoDestino,
      correoSupervisor: sesion.correo,
      correoSolicitante: solicitud.correoSolicitante,
      comentario: comentarioLimpio,
      notificacion: notificacion,
    });

    return {
      ok: true,
      mensaje: "La solicitud cambió a " + etiquetaEstado_(estadoDestino) + ".",
      notificacion: notificacion,
    };
  } finally {
    bloqueo.releaseLock();
  }
}

function obtenerSesionInterna_(libro) {
  var correo = normalizarEmail_(Session.getActiveUser().getEmail());
  if (!correo) {
    return {
      autorizado: false,
      correo: "",
      nombre: "",
      regiones: [],
      motivo:
        "Google no proporcionó el correo de la sesión. Abre la aplicación con la cuenta autorizada.",
    };
  }

  var coincidencias = leerSupervisores_(libro).filter(function (supervisor) {
    return supervisor.correo === correo;
  });
  var regiones = [];
  coincidencias.forEach(function (supervisor) {
    if (regiones.indexOf(supervisor.region) === -1) {
      regiones.push(supervisor.region);
    }
  });

  if (!coincidencias.length) {
    return {
      autorizado: false,
      correo: correo,
      nombre: "",
      regiones: [],
      motivo: "Tu correo no está registrado en la pestaña Supervisores.",
    };
  }

  return {
    autorizado: true,
    correo: correo,
    nombre: coincidencias[0].nombre || correo,
    regiones: regiones.sort(),
    motivo: "",
  };
}

function leerSupervisores_(libro) {
  var hoja = obtenerHoja_(libro, STOCK_CONFIG.SHEETS.SUPERVISORS, false);
  var ultimaFila = hoja.getLastRow();
  if (ultimaFila < 2) return [];

  var mapa = construirMapaEncabezados_(hoja);
  var columnaNombre = buscarColumna_(
    mapa,
    STOCK_CONFIG.SUPERVISOR_HEADERS.NAME,
    true
  );
  var columnaCorreo = buscarColumna_(
    mapa,
    ["Correo", "Correo Supervisor", "Supervisor Responsable"],
    true
  );
  var columnaRegion = buscarColumna_(
    mapa,
    ["Region", "Región"],
    true
  );
  var valores = hoja
    .getRange(2, 1, ultimaFila - 1, hoja.getLastColumn())
    .getDisplayValues();

  return valores
    .map(function (fila) {
      return {
        nombre: String(valorPorColumna_(fila, columnaNombre) || "").trim(),
        correo: normalizarEmail_(valorPorColumna_(fila, columnaCorreo)),
        region: normalizarRegion_(valorPorColumna_(fila, columnaRegion)),
      };
    })
    .filter(function (supervisor) {
      return supervisor.correo && supervisor.region;
    });
}

function obtenerSupervisorPorRegion_(libro, region) {
  var regionNormalizada = normalizarRegion_(region);
  var coincidencias = leerSupervisores_(libro).filter(function (supervisor) {
    return supervisor.region === regionNormalizada;
  });
  var correos = {};
  coincidencias.forEach(function (supervisor) {
    correos[supervisor.correo] = true;
  });
  if (Object.keys(correos).length > 1) {
    throw new Error(
      "La región " + regionNormalizada + " tiene más de un supervisor asignado."
    );
  }
  return coincidencias.length ? coincidencias[0] : null;
}

function columnasSolicitud_(hoja) {
  var mapa = construirMapaEncabezados_(hoja);
  return {
    marcaTemporal: buscarColumna_(mapa, "Marca temporal", true),
    nombre: buscarColumna_(mapa, "Nombre", true),
    numeroTienda: buscarColumna_(
      mapa,
      ["Numero tienda", "Número tienda", "Número de tienda"],
      true
    ),
    region: buscarColumna_(mapa, ["Region", "Región"], true),
    distribuidor: buscarColumna_(mapa, "Distribuidor", true),
    marca: buscarColumna_(mapa, "Marca", true),
    modelo: buscarColumna_(mapa, "Modelo", true),
    cantidad: buscarColumna_(
      mapa,
      STOCK_CONFIG.RESPONSE_HEADERS.QUANTITY,
      true
    ),
    correoSolicitante: buscarColumna_(
      mapa,
      STOCK_CONFIG.RESPONSE_HEADERS.REQUESTER_EMAIL,
      true
    ),
    id: buscarColumna_(mapa, "ID Solicitud", true),
    estado: buscarColumna_(mapa, "Estado", true),
  };
}

function leerSolicitudDesdeFila_(libro, fila, columnas, numeroFila) {
  return {
    fila: numeroFila,
    id: String(valorPorColumna_(fila, columnas.id) || "").trim(),
    marcaTemporal: serializarFecha_(
      valorPorColumna_(fila, columnas.marcaTemporal),
      libro
    ),
    nombre: String(valorPorColumna_(fila, columnas.nombre) || "").trim(),
    numeroTienda: String(
      valorPorColumna_(fila, columnas.numeroTienda) || ""
    ).trim(),
    region: normalizarRegion_(valorPorColumna_(fila, columnas.region)),
    distribuidor: String(
      valorPorColumna_(fila, columnas.distribuidor) || ""
    ).trim(),
    marca: String(valorPorColumna_(fila, columnas.marca) || "").trim(),
    modelo: String(valorPorColumna_(fila, columnas.modelo) || "").trim(),
    cantidad: valorPorColumna_(fila, columnas.cantidad),
    correoSolicitante: normalizarEmail_(
      valorPorColumna_(fila, columnas.correoSolicitante)
    ),
    estado: normalizarEstado_(valorPorColumna_(fila, columnas.estado)),
  };
}

function leerSolicitudPorFila_(libro, hoja, numeroFila) {
  var columnas = columnasSolicitud_(hoja);
  var fila = hoja
    .getRange(numeroFila, 1, 1, hoja.getLastColumn())
    .getValues()[0];
  return leerSolicitudDesdeFila_(libro, fila, columnas, numeroFila);
}

function leerSolicitudes_(libro) {
  var hoja = obtenerHoja_(libro, STOCK_CONFIG.SHEETS.RESPONSES, false);
  var ultimaFila = hoja.getLastRow();
  if (ultimaFila < 2) return [];
  var columnas = columnasSolicitud_(hoja);
  var filas = hoja
    .getRange(2, 1, ultimaFila - 1, hoja.getLastColumn())
    .getValues();

  return filas
    .map(function (fila, indice) {
      return leerSolicitudDesdeFila_(libro, fila, columnas, indice + 2);
    })
    .filter(function (solicitud) {
      return solicitud.id;
    })
    .sort(function (a, b) {
      return b.fila - a.fila;
    });
}

function localizarSolicitud_(libro, hoja, idSolicitud) {
  var columnas = columnasSolicitud_(hoja);
  var ultimaFila = hoja.getLastRow();
  if (ultimaFila < 2) return null;
  var buscador = hoja
    .getRange(2, columnas.id, ultimaFila - 1, 1)
    .createTextFinder(String(idSolicitud || "").trim())
    .matchEntireCell(true)
    .findNext();
  if (!buscador) return null;

  return {
    fila: buscador.getRow(),
    columnaEstado: columnas.estado,
    solicitud: leerSolicitudPorFila_(libro, hoja, buscador.getRow()),
  };
}

function normalizarEstado_(estado) {
  var normalizado = normalizarTexto_(estado)
    .replace(/\s+/g, "_")
    .toUpperCase();
  if (normalizado === "EN_REVISIÓN") return STOCK_CONFIG.STATES.REVIEW;
  return normalizado;
}

function validarTransicion_(origen, destino) {
  var permitidas = {};
  permitidas[STOCK_CONFIG.STATES.PENDING] = [STOCK_CONFIG.STATES.REVIEW];
  permitidas[STOCK_CONFIG.STATES.REVIEW] = [
    STOCK_CONFIG.STATES.APPROVED,
    STOCK_CONFIG.STATES.REJECTED,
  ];
  permitidas[STOCK_CONFIG.STATES.APPROVED] = [];
  permitidas[STOCK_CONFIG.STATES.REJECTED] = [];

  if (!permitidas[origen] || permitidas[origen].indexOf(destino) === -1) {
    throw new Error(
      "No se permite cambiar de " +
        etiquetaEstado_(origen) +
        " a " +
        etiquetaEstado_(destino) +
        "."
    );
  }
}

function limpiarComentarioParaEstado_(estado, comentario) {
  if (
    estado !== STOCK_CONFIG.STATES.APPROVED &&
    estado !== STOCK_CONFIG.STATES.REJECTED
  ) {
    return "";
  }
  return String(comentario || "").trim();
}

function etiquetaEstado_(estado) {
  var etiquetas = {};
  etiquetas[STOCK_CONFIG.STATES.PENDING] = "Pendiente";
  etiquetas[STOCK_CONFIG.STATES.REVIEW] = "En revisión";
  etiquetas[STOCK_CONFIG.STATES.APPROVED] = "Aprobada";
  etiquetas[STOCK_CONFIG.STATES.REJECTED] = "Rechazada";
  return etiquetas[estado] || estado;
}

function registrarHistorial_(libro, movimiento) {
  var hoja = obtenerHoja_(libro, STOCK_CONFIG.SHEETS.HISTORY, true);
  asegurarEncabezadosHistorial_(hoja);
  var mapa = construirMapaEncabezados_(hoja);
  var fila = new Array(hoja.getLastColumn()).fill("");

  fila[buscarColumna_(mapa, "ID Movimiento", true) - 1] = crearId_("MOV");
  fila[buscarColumna_(mapa, "ID Solicitud", true) - 1] = movimiento.idSolicitud;
  fila[buscarColumna_(mapa, "Estado Anterior", true) - 1] = movimiento.estadoAnterior;
  fila[buscarColumna_(mapa, "Estado Actual", true) - 1] = movimiento.estadoActual;
  fila[
    buscarColumna_(
      mapa,
      ["Correo", "Correo Supervisor", "Supervisor Responsable"],
      true
    ) - 1
  ] = movimiento.correoSupervisor || movimiento.correo || "SISTEMA";
  fila[buscarColumna_(mapa, "Correo Solicitante", true) - 1] =
    movimiento.correoSolicitante || "";
  fila[buscarColumna_(mapa, "Fecha", true) - 1] = new Date();
  fila[buscarColumna_(mapa, "Comentario", true) - 1] = movimiento.comentario || "";
  fila[buscarColumna_(mapa, ["Notificacion", "Notificación"], true) - 1] =
    movimiento.notificacion || "";

  hoja.appendRow(fila);
}

function leerHistorial_(libro) {
  var hoja = obtenerHoja_(libro, STOCK_CONFIG.SHEETS.HISTORY, false);
  var ultimaFila = hoja.getLastRow();
  if (ultimaFila < 2) return [];
  var mapa = construirMapaEncabezados_(hoja);
  var columnas = {
    idMovimiento: buscarColumna_(mapa, "ID Movimiento", true),
    idSolicitud: buscarColumna_(mapa, "ID Solicitud", true),
    anterior: buscarColumna_(mapa, "Estado Anterior", true),
    actual: buscarColumna_(mapa, "Estado Actual", true),
    correo: buscarColumna_(
      mapa,
      ["Correo", "Correo Supervisor", "Supervisor Responsable"],
      true
    ),
    correoSolicitante: buscarColumna_(
      mapa,
      "Correo Solicitante",
      false
    ),
    fecha: buscarColumna_(mapa, "Fecha", true),
    comentario: buscarColumna_(mapa, "Comentario", true),
    notificacion: buscarColumna_(
      mapa,
      ["Notificacion", "Notificación"],
      true
    ),
  };
  var filas = hoja
    .getRange(2, 1, ultimaFila - 1, hoja.getLastColumn())
    .getValues();

  return filas
    .map(function (fila, indice) {
      return {
        fila: indice + 2,
        idMovimiento: String(
          valorPorColumna_(fila, columnas.idMovimiento) || ""
        ),
        idSolicitud: String(
          valorPorColumna_(fila, columnas.idSolicitud) || ""
        ),
        estadoAnterior: String(
          valorPorColumna_(fila, columnas.anterior) || ""
        ),
        estadoActual: String(valorPorColumna_(fila, columnas.actual) || ""),
        correo: String(valorPorColumna_(fila, columnas.correo) || ""),
        correoSupervisor: String(
          valorPorColumna_(fila, columnas.correo) || ""
        ),
        correoSolicitante: String(
          valorPorColumna_(fila, columnas.correoSolicitante) || ""
        ),
        fecha: serializarFecha_(valorPorColumna_(fila, columnas.fecha), libro),
        comentario: String(
          valorPorColumna_(fila, columnas.comentario) || ""
        ),
        notificacion: String(
          valorPorColumna_(fila, columnas.notificacion) || ""
        ),
      };
    })
    .filter(function (movimiento) {
      return movimiento.idSolicitud;
    })
    .sort(function (a, b) {
      return b.fila - a.fila;
    });
}

function enviarNotificacion_(solicitud, estado, correo, comentario) {
  if (!STOCK_CONFIG.NOTIFY_ON_STATUS[estado]) return "NO_REQUERIDA";
  if (!correo) return "SIN_CORREO_SOLICITANTE";

  var contenidoEstado = contenidoCorreoEstado_(estado);
  var asunto = "[Stock celulares] " + solicitud.id + " - " + contenidoEstado.asunto;
  var comentarioLimpio = String(comentario || "").trim();
  var detalleComentario = comentarioLimpio
    ? "\nComentario: " + comentarioLimpio
    : "";
  var cuerpo =
    "Hola " +
    (solicitud.nombre || "solicitante") +
    ",\n\n" +
    contenidoEstado.mensaje +
    "\n\nID de solicitud: " +
    solicitud.id +
    ".\n\n" +
    "Región: " +
    solicitud.region +
    "\nTienda: " +
    solicitud.numeroTienda +
    "\nSolicitante: " +
    solicitud.nombre +
    "\nEquipo: " +
    solicitud.marca +
    " " +
    solicitud.modelo +
    "\nCantidad solicitada: " +
    solicitud.cantidad +
    detalleComentario;
  var html =
    '<div style="font-family:Arial,sans-serif;color:#172033;line-height:1.5">' +
    '<h2 style="margin-bottom:8px">' +
    escaparHtml_(contenidoEstado.titulo) +
    "</h2>" +
    "<p>Hola " +
    escaparHtml_(solicitud.nombre || "solicitante") +
    ",</p><p>" +
    escaparHtml_(contenidoEstado.mensaje) +
    "</p>" +
    '<table style="border-collapse:collapse;width:100%;max-width:560px">' +
    filaCorreo_("ID de solicitud", solicitud.id) +
    filaCorreo_("Región", solicitud.region) +
    filaCorreo_("Tienda", solicitud.numeroTienda) +
    filaCorreo_("Solicitante", solicitud.nombre) +
    filaCorreo_("Distribuidor", solicitud.distribuidor) +
    filaCorreo_("Equipo", solicitud.marca + " " + solicitud.modelo) +
    filaCorreo_("Cantidad solicitada", solicitud.cantidad) +
    filaCorreo_("Estado", etiquetaEstado_(estado)) +
    (comentarioLimpio ? filaCorreo_("Comentario", comentarioLimpio) : "") +
    "</table></div>";

  try {
    MailApp.sendEmail({
      to: correo,
      subject: asunto,
      body: cuerpo,
      htmlBody: html,
      name: STOCK_CONFIG.APP_NAME,
    });
    return "ENVIADA";
  } catch (error) {
    return "ERROR: " + String(error.message || error).slice(0, 180);
  }
}

function contenidoCorreoEstado_(estado) {
  var contenidos = {};
  contenidos[STOCK_CONFIG.STATES.PENDING] = {
    asunto: "Solicitud recibida",
    titulo: "Recibimos tu solicitud",
    mensaje: "Tu solicitud fue recibida y está pendiente de revisión.",
  };
  contenidos[STOCK_CONFIG.STATES.REVIEW] = {
    asunto: "Solicitud en revisión",
    titulo: "Tu solicitud está en revisión",
    mensaje: "El supervisor ya está revisando tu solicitud.",
  };
  contenidos[STOCK_CONFIG.STATES.APPROVED] = {
    asunto: "Solicitud aceptada",
    titulo: "Tu solicitud fue aceptada",
    mensaje: "Tu solicitud fue aceptada por el supervisor.",
  };
  contenidos[STOCK_CONFIG.STATES.REJECTED] = {
    asunto: "Solicitud rechazada",
    titulo: "Tu solicitud fue rechazada",
    mensaje: "Tu solicitud fue rechazada por el supervisor.",
  };
  return contenidos[estado] || {
    asunto: etiquetaEstado_(estado),
    titulo: etiquetaEstado_(estado),
    mensaje: "Tu solicitud cambió de estado.",
  };
}

function filaCorreo_(etiqueta, valor) {
  return (
    '<tr><td style="padding:8px;border:1px solid #d9e0ea;background:#f5f7fb;font-weight:bold">' +
    escaparHtml_(etiqueta) +
    '</td><td style="padding:8px;border:1px solid #d9e0ea">' +
    escaparHtml_(valor) +
    "</td></tr>"
  );
}
