const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const enviados = [];
const contexto = vm.createContext({
  console,
  MailApp: {
    sendEmail(mensaje) {
      enviados.push(mensaje);
    },
  },
});

for (const archivo of [
  "backend/config.js",
  "backend/utils.js",
  "backend/solicitudes.js",
]) {
  const ruta = path.join(__dirname, "..", archivo);
  vm.runInContext(fs.readFileSync(ruta, "utf8"), contexto, { filename: ruta });
}

const encabezados = [
  "Marca temporal",
  "Nombre",
  "Numero tienda",
  "Region",
  "Distribuidor",
  "Marca",
  "Modelo",
  "Cantidad a solicitar",
  "Correo electronico",
  "ID Solicitud",
  "Estado",
];
const hoja = {
  getLastColumn() {
    return encabezados.length;
  },
  getRange() {
    return {
      getDisplayValues() {
        return [encabezados];
      },
    };
  },
};
const columnas = contexto.columnasSolicitud_(hoja);
const solicitud = contexto.leerSolicitudDesdeFila_(
  {},
  [
    "26/08/2026 10:00:00",
    "Gerente de prueba",
    "101",
    "CLN",
    "Distribuidor",
    "Marca",
    "Modelo",
    3,
    "GERENTE@EJEMPLO.COM ",
    "SOL-PRUEBA",
    "PENDIENTE",
  ],
  columnas,
  2
);

assert.equal(solicitud.cantidad, 3);
assert.equal(solicitud.correoSolicitante, "gerente@ejemplo.com");

const casos = [
  ["EN_REVISION", "Solicitud en revisión", "Tu solicitud está en revisión"],
  ["APROBADA", "Solicitud aceptada", "Tu solicitud fue aceptada"],
  ["RECHAZADA", "Solicitud rechazada", "Tu solicitud fue rechazada"],
];

for (const [estado, asunto, titulo] of casos) {
  const comentario = estado === "RECHAZADA" ? "Falta documentación" : "";
  const resultado = contexto.enviarNotificacion_(
    solicitud,
    estado,
    solicitud.correoSolicitante,
    comentario
  );
  assert.equal(resultado, "ENVIADA");
  const enviado = enviados.at(-1);
  assert.equal(enviado.to, "gerente@ejemplo.com");
  assert.match(enviado.subject, new RegExp(asunto));
  assert.match(enviado.htmlBody, new RegExp(titulo));
  if (comentario) assert.match(enviado.htmlBody, /Falta documentación/);
}

const totalAntes = enviados.length;
assert.equal(contexto.STOCK_CONFIG.INITIAL_STATE, "EN_REVISION");
assert.equal(
  contexto.limpiarComentarioParaEstado_("EN_REVISION", "No debe guardarse"),
  ""
);
assert.equal(
  contexto.limpiarComentarioParaEstado_("APROBADA", "  Autorizada  "),
  "Autorizada"
);
assert.equal(
  contexto.limpiarComentarioParaEstado_("RECHAZADA", "  Sin existencia  "),
  "Sin existencia"
);
assert.equal(
  contexto.enviarNotificacion_(
    solicitud,
    "PENDIENTE",
    solicitud.correoSolicitante,
    ""
  ),
  "NO_REQUERIDA"
);
assert.equal(
  contexto.enviarNotificacion_(solicitud, "PENDIENTE", "", ""),
  "NO_REQUERIDA"
);
assert.equal(enviados.length, totalAntes);

console.log("Notificaciones al solicitante: OK");
