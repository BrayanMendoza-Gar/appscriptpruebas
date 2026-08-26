function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu("Stock de celulares")
      .addItem("Configurar sistema", "configurarSistema")
      .addItem("Verificar configuración", "diagnosticarSistema")
      .addToUi();
  } catch (error) {
    console.log("El menú solo está disponible en un proyecto vinculado.");
  }
}

function configurarSistema(referenciaHoja) {
  var libro = referenciaHoja
    ? obtenerLibroDesdeReferencia_(referenciaHoja)
    : obtenerLibro_();
  PropertiesService.getScriptProperties().setProperty(
    STOCK_CONFIG.SPREADSHEET_PROPERTY,
    libro.getId()
  );

  var respuestas = obtenerHoja_(
    libro,
    STOCK_CONFIG.SHEETS.RESPONSES,
    false
  );
  var supervisores = obtenerHoja_(
    libro,
    STOCK_CONFIG.SHEETS.SUPERVISORS,
    true
  );
  var historial = obtenerHoja_(
    libro,
    STOCK_CONFIG.SHEETS.HISTORY,
    true
  );

  var encabezadosRespuestas = asegurarEncabezados_(respuestas, [
    STOCK_CONFIG.RESPONSE_HEADERS.REQUEST_ID,
    STOCK_CONFIG.RESPONSE_HEADERS.STATUS,
  ]);
  var encabezadosSupervisores = asegurarEncabezados_(supervisores, [
    STOCK_CONFIG.SUPERVISOR_HEADERS.NAME,
    STOCK_CONFIG.SUPERVISOR_HEADERS.EMAIL,
    STOCK_CONFIG.SUPERVISOR_HEADERS.REGION,
  ]);
  var encabezadosHistorial = asegurarEncabezadosHistorial_(historial);

  var solicitudesInicializadas = inicializarSolicitudesExistentes_(libro);
  var activadorCreado = asegurarActivadorFormulario_(libro);
  var diagnostico = diagnosticarSistema_(libro);
  var resultado = {
    ok: diagnostico.ok,
    mensaje: diagnostico.ok
      ? "Sistema configurado correctamente."
      : "La configuración terminó con observaciones.",
    solicitudesInicializadas: solicitudesInicializadas,
    activadorCreado: activadorCreado,
    encabezadosAgregados: {
      respuestas: encabezadosRespuestas,
      supervisores: encabezadosSupervisores,
      historial: encabezadosHistorial,
    },
    observaciones: diagnostico.observaciones,
  };

  if (resultado.ok) {
    PropertiesService.getScriptProperties().setProperty(
      STOCK_CONFIG.READY_PROPERTY,
      libro.getId()
    );
  }

  console.log(JSON.stringify(resultado, null, 2));
  return resultado;
}

function asegurarSistemaConfigurado_(libro) {
  var configuradoPara = PropertiesService.getScriptProperties().getProperty(
    STOCK_CONFIG.READY_PROPERTY
  );
  if (configuradoPara === libro.getId()) return;

  var resultado = configurarSistema(libro.getId());
  if (!resultado.ok) {
    throw new Error(
      "No fue posible completar la configuración: " +
        resultado.observaciones.join(" ")
    );
  }
}

function asegurarEncabezadosHistorial_(hoja) {
  var agregados = asegurarEncabezados_(hoja, [
    "ID Movimiento",
    "ID Solicitud",
    "Estado Anterior",
    "Estado Actual",
  ]);
  var mapa = construirMapaEncabezados_(hoja);
  if (
    !buscarColumna_(
      mapa,
      ["Correo", "Correo Supervisor", "Supervisor Responsable"],
      false
    )
  ) {
    agregados = agregados.concat(asegurarEncabezados_(hoja, ["Correo"]));
  }
  return agregados.concat(
    asegurarEncabezados_(hoja, [
      "Correo Solicitante",
      "Fecha",
      "Comentario",
      "Notificacion",
    ])
  );
}

function diagnosticarSistema() {
  var resultado = diagnosticarSistema_(obtenerLibro_());
  console.log(JSON.stringify(resultado, null, 2));
  return resultado;
}

function diagnosticarSistema_(libro) {
  var observaciones = [];
  var nombres = STOCK_CONFIG.SHEETS;
  var respuestas = libro.getSheetByName(nombres.RESPONSES);
  var supervisores = libro.getSheetByName(nombres.SUPERVISORS);
  var historial = libro.getSheetByName(nombres.HISTORY);

  if (!respuestas) observaciones.push('Falta la pestaña "' + nombres.RESPONSES + '".');
  if (!supervisores) observaciones.push('Falta la pestaña "' + nombres.SUPERVISORS + '".');
  if (!historial) observaciones.push('Falta la pestaña "' + nombres.HISTORY + '".');

  if (supervisores) {
    try {
      var lista = leerSupervisores_(libro);
      var porRegion = {};
      lista.forEach(function (supervisor) {
        if (!porRegion[supervisor.region]) porRegion[supervisor.region] = {};
        porRegion[supervisor.region][supervisor.correo] = true;
      });
      Object.keys(porRegion).forEach(function (region) {
        if (Object.keys(porRegion[region]).length > 1) {
          observaciones.push(
            "La región " + region + " está asignada a más de un supervisor."
          );
        }
      });
      if (!lista.length) observaciones.push("No hay supervisores registrados.");
    } catch (error) {
      observaciones.push(error.message);
    }
  }

  return {
    ok: observaciones.length === 0,
    correoActivo: normalizarEmail_(Session.getActiveUser().getEmail()),
    observaciones: observaciones,
  };
}

function asegurarActivadorFormulario_(libro) {
  var nombreFuncion = "alEnviarFormulario";
  var existe = ScriptApp.getProjectTriggers().some(function (activador) {
    return (
      activador.getHandlerFunction() === nombreFuncion &&
      activador.getTriggerSourceId() === libro.getId()
    );
  });

  if (existe) return false;

  ScriptApp.newTrigger(nombreFuncion)
    .forSpreadsheet(libro)
    .onFormSubmit()
    .create();
  return true;
}

function inicializarSolicitudesExistentes_(libro) {
  var hoja = obtenerHoja_(libro, STOCK_CONFIG.SHEETS.RESPONSES, false);
  var ultimaFila = hoja.getLastRow();
  if (ultimaFila < 2) return 0;

  var mapa = construirMapaEncabezados_(hoja);
  var columnaMarcaTemporal = buscarColumna_(
    mapa,
    STOCK_CONFIG.RESPONSE_HEADERS.TIMESTAMP,
    true
  );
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
  var valores = hoja
    .getRange(2, 1, ultimaFila - 1, hoja.getLastColumn())
    .getValues();
  var inicializadas = 0;

  valores.forEach(function (fila, indice) {
    if (!valorPorColumna_(fila, columnaMarcaTemporal)) return;

    var numeroFila = indice + 2;
    var id = valorPorColumna_(fila, columnaId);
    var estado = valorPorColumna_(fila, columnaEstado);
    var cambio = false;

    if (!id) {
      id = crearId_("SOL");
      hoja.getRange(numeroFila, columnaId).setValue(id);
      cambio = true;
    }
    if (!estado) {
      estado = STOCK_CONFIG.INITIAL_STATE;
      hoja.getRange(numeroFila, columnaEstado).setValue(estado);
      cambio = true;
    }

    if (cambio) {
      registrarHistorial_(libro, {
        idSolicitud: id,
        estadoAnterior: "NUEVA",
        estadoActual: estado,
        correoSupervisor: "SISTEMA",
        correoSolicitante: normalizarEmail_(
          valorPorColumna_(
            fila,
            buscarColumna_(
              mapa,
              STOCK_CONFIG.RESPONSE_HEADERS.REQUESTER_EMAIL,
              false
            )
          )
        ),
        comentario: "Solicitud existente inicializada durante la configuración.",
        notificacion: "NO_ENVIADA_CONFIGURACION",
      });
      inicializadas += 1;
    }
  });

  return inicializadas;
}
