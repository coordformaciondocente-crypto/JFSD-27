/**
 * Jornada de Formación y Superación Docente · UVP — Apps Script (versión 3)
 *
 * Pestañas que crea y usa en la hoja:
 *   Inscripciones            registro de docentes y cursos elegidos
 *   Enlaces Zoom             ligas de cada sesión virtual (pega aquí constancias-PRIVADO/enlaces_zoom.csv)
 *   Envíos Zoom              bitácora de ligas enviadas (no se repiten)
 *   Códigos de constancia    un código por curso (pega aquí constancias-PRIVADO/codigos_constancias.csv)
 *   Asistencia               opcional: Curso ID | Matrícula | Nombre — si un curso tiene lista, solo esas matrículas emiten
 *   Constancias              constancias emitidas, encuesta y trazabilidad
 *
 * Después de cada cambio: Implementar → Administrar implementaciones → editar → Nueva versión.
 * El bloque OFFERINGS lo regenera herramientas/excel_a_catalogo.py a partir del Excel maestro.
 */

/* ===================== CONFIGURACIÓN ===================== */
const SITE_URL = "PEGA_AQUI_LA_URL_DE_GITHUB_PAGES";        // p. ej. https://usuario.github.io/jornada-uvp/
const CONTACT_EMAIL = "coord.formaciondocente@uvp.mx";
const CONTACT_PHONE = "(222) 266 94 88, ext. 777";
const REGISTRATION_OPEN = true;                              // false = cierra inscripciones
const MIN_COURSES = 3;
const CERT_OPEN = "2026-12-21T09:00:00-06:00";               // antes de esta fecha el sitio no muestra nada de constancias
const CERT_CLOSE = "";                                       // vacío = sin cierre
const REQUIRE_ATTENDANCE_LIST = false;                       // true = solo emiten las matrículas de la pestaña Asistencia
const FOLIO_PREFIX = "JFSD27";
const TZ = "America/Mexico_City";
const STATS_CACHE_SECONDS = 15;

/* ===================== HOJAS ===================== */
const SHEET_NAME = "Inscripciones";
const HEADERS = [
  "Fecha de registro", "Folio", "Nombre completo", "Correo", "Plantel",
  "División o área", "Tipo de personal", "Nivel académico", "Nivel de posgrado",
  "Programa(s)", "Antigüedad UVP", "Matrícula docente o administrativa",
  "Cursos (IDs JSON)", "Consentimiento de privacidad"
];
const OLD_HEADER_NAMES = { 11: "Clave docente o administrativa", 12: "Sesiones (IDs JSON)" };
const CODES_SHEET = "Códigos de constancia";
const CODES_HEADERS = ["Código", "Curso ID", "Curso o taller", "Fecha", "Horario", "Horas", "Clasificación", "Inicio", "Cierre", "Activo"];
const ZOOM_SHEET = "Enlaces Zoom";
const ZOOM_HEADERS = ["Curso ID", "Fecha", "Horario", "Curso", "Enlace de Zoom", "ID de reunión", "Código de acceso", "Sala"];
const ZOOM_LOG_SHEET = "Envíos Zoom";
const ATT_SHEET = "Asistencia";
const CERT_SHEET = "Constancias";
const CERT_HEADERS = [
  "Fecha de registro", "Folio", "Nombre completo", "Matrícula", "Código", "Curso ID", "Curso o taller",
  "Fecha(s) de impartición", "Horario", "Horas", "Clasificación", "Plantilla", "Estatus", "Fecha de emisión",
  "Inscrito en la jornada", "R1 Contenido pertinente", "R2 Dominio del facilitador", "R3 Contribuye a mi desarrollo",
  "R4 Organización y recursos", "Comentario", "Descargas", "Última descarga", "Historial"
];
const C = { fecha: 0, folio: 1, nombre: 2, matricula: 3, codigo: 4, cursoId: 5, curso: 6, fechas: 7, horario: 8, horas: 9,
  tipo: 10, plantilla: 11, estatus: 12, emision: 13, inscrito: 14, r1: 15, r2: 16, r3: 17, r4: 18, comentario: 19,
  descargas: 20, ultima: 21, historial: 22 };
const CERT_OK = "Emitida";
const CERT_REVOKED = "Revocada";
const LIKERT = ["Totalmente de acuerdo", "De acuerdo", "Parcialmente de acuerdo", "En desacuerdo"];

/* Oferta: [id, título, cupo, horas, tipo, modalidad, [[fecha, inicio, fin, modalidad, aula], ...]]
   Un curso con varias fechas es UNA inscripción con UN solo cupo. */
const OFFERINGS = [
  ["D3V", "Diseño de instrumentos de evaluación en la era digital, innovación y eficiencia con IA", 50, 2.0, "Curso", "Virtual", [["2026-12-21", "09:00", "11:00", "Virtual", "Zoom"]]],
  ["B4V", "Estrategias de ciberseguridad y protección de la información en entornos educativos", 30, 2.0, "Curso", "Presencial", [["2026-12-21", "15:00", "17:00", "Presencial", "Aula 6004 · Teocalli"]]],
  ["PS9P", "¿Cómo ayudar a que el estudiante gestione sus emociones durante la clase desde una perspectiva académica?", 30, 2.0, "Curso", "Presencial", [["2026-12-21", "15:00", "17:00", "Presencial", "Aula 6003 · Teocalli"]]],
  ["D1V", "Momentos Clave: Estructurando la evaluación en el aula y estrategias de retroalimentación efectiva", 50, 2.0, "Curso", "Virtual", [["2026-12-22", "12:00", "14:00", "Virtual", "Zoom"]]],
  ["P1V", "Diseño y estructuración de secuencias didacticas", 50, 2.0, "Curso", "Virtual", [["2026-12-23", "15:00", "17:00", "Virtual", "Zoom"]]],
  ["P11P", "Empoderamiento y autoridad asertiva en el aula", 30, 2.0, "Curso", "Presencial", [["2026-12-28", "09:00", "11:00", "Presencial", "Aula 6003 · Teocalli"]]],
  ["D2P", "Pausas activas y técnicas de mindfulness o atención plena en el aula", 30, 2.0, "Curso", "Presencial", [["2026-12-28", "15:00", "17:00", "Presencial", "Aula 6003 · Teocalli"]]],
  ["PS10P", "Primeros Auxilios Psicológicos y Gestión de Crisis en el Aula", 30, 2.0, "Curso", "Presencial", [["2026-12-29", "15:00", "17:00", "Presencial", "Aula 6003 · Teocalli"]]],
  ["F1V", "Divulgación científica: el conocimiento más allá del aula", 50, 2.0, "Curso", "Virtual", [["2026-12-30", "09:00", "11:00", "Virtual", "Zoom"]]],
  ["F2V", "La ética del cuidado en la docencia, humanizando la educación desde la empatía y la coresponsabilidad", 50, 2.0, "Curso", "Virtual", [["2027-01-04", "12:00", "14:00", "Virtual", "Zoom"]]],
  ["E2V", "Aprende a usar Power BI", 20, 8.0, "Curso", "Presencial", [["2027-01-04", "15:00", "17:00", "Presencial", "Sala de cómputo 7 · Edificio Kukulcán"], ["2027-01-06", "15:00", "17:00", "Presencial", "Sala de cómputo 7 · Edificio Kukulcán"], ["2027-01-11", "15:00", "17:00", "Presencial", "Sala de cómputo 7 · Edificio Kukulcán"], ["2027-01-13", "15:00", "17:00", "Presencial", "Sala de cómputo 7 · Edificio Kukulcán"]]],
  ["P10P", "Metodologías activas en la educación superior: aprendizaje basado en retos, investigación y servicio", 30, 3.0, "Taller", "Presencial", [["2027-01-04", "15:00", "18:00", "Presencial", "Aula 6004 · Teocalli"]]],
  ["PS11P", "Salud mental y bienestar digital en el docente: ansiedad, atención y uso de pantallas", 30, 2.0, "Curso", "Presencial", [["2027-01-04", "15:00", "17:00", "Presencial", "Aula 6003 · Teocalli"]]],
  ["P6P", "Arte-terapia en el aula: creatividad, expresión y bienestar", 20, 3.0, "Taller", "Presencial", [["2027-01-05", "09:00", "12:00", "Presencial", "Ágora · Teocalli"]]],
  ["T2P", "Introducción a la IA agéntica", 15, 9.0, "Certificado", "Presencial", [["2027-01-05", "09:00", "12:00", "Presencial", "Aula móvil 6301 · Teocalli"], ["2027-01-07", "09:00", "12:00", "Presencial", "Aula móvil 6301 · Teocalli"], ["2027-01-12", "09:00", "12:00", "Presencial", "Aula móvil 6301 · Teocalli"]]],
  ["D4P", "Proyectos formativos y retroalimentación efectiva", 30, 2.0, "Curso", "Presencial", [["2027-01-05", "09:00", "11:00", "Presencial", "Aula 6104 · Teocalli"]]],
  ["T6P", "Realidad extendida y simulación inmersiva en el aula", 30, 3.0, "Curso", "Presencial", [["2027-01-05", "09:00", "12:00", "Presencial", "Laboratorio de Cómputo 1 · Teocalli"]]],
  ["F3V", "Dilemas éticos que viven los docentes, diálogos reflexivos para concretar criterios para tomar decisiones", 50, 2.0, "Curso", "Virtual", [["2027-01-05", "12:00", "14:00", "Virtual", "Zoom"]]],
  ["T1P", "Tecnología para educar, manejo básico de equipos y proyectores", 30, 2.0, "Curso", "Presencial", [["2027-01-05", "15:00", "17:00", "Presencial", "Aula 6103 · Teocalli"]]],
  ["E6P", "Búsqueda Bibliográfica y Curaduría de Literatura Científica Asistida por IA", 30, 2.0, "Curso", "Virtual", [["2027-01-06", "09:00", "11:00", "Virtual", "Zoom"]]],
  ["E7P", "Evaluación por niveles de conocimiento y desempeño", 30, 2.0, "Curso", "Presencial", [["2027-01-06", "09:00", "11:00", "Presencial", "Aula 6005 · Teocalli"]]],
  ["E5P", "Pensamiento Analítico y Lógico", 30, 2.0, "Curso", "Presencial", [["2027-01-06", "09:00", "11:00", "Presencial", "Aula 6003 · Teocalli"]]],
  ["F4V", "Filosofía y educación en México, voces y reflexiones de nuestros autores", 50, 2.0, "Curso", "Virtual", [["2027-01-06", "12:00", "14:00", "Virtual", "Zoom"]]],
  ["P2V", "Diseño Universal del Aprendizaje (DUA).", 50, 2.0, "Curso", "Virtual", [["2027-01-07", "09:00", "11:00", "Virtual", "Zoom"]]],
  ["P5V", "Diseño de instrumentos inclusivos y retroalimentación efectiva", 50, 2.0, "Curso", "Virtual", [["2027-01-07", "09:00", "11:00", "Virtual", "Zoom"]]],
  ["D5P", "Estrategias didácticas para motivar al estudiante universitario", 30, 2.0, "Curso", "Presencial", [["2027-01-07", "09:00", "11:00", "Presencial", "Aula 6104 · Teocalli"]]],
  ["G1V", "Protocolos de atención ante situaciones de género, violencia o discriminación de la UVP", 50, 2.0, "Curso", "Virtual", [["2027-01-07", "12:00", "14:00", "Virtual", "Zoom"]]],
  ["E8V", "Bioinformática aplicada a las ciencias biomédicas", 50, 4.0, "Curso", "Virtual", [["2027-01-07", "15:00", "17:00", "Virtual", "Zoom"], ["2027-01-14", "15:00", "17:00", "Virtual", "Zoom"]]],
  ["F5V", "El Método trascendental y su aplicación en un aula hologramática", 50, 2.0, "Curso", "Virtual", [["2027-01-07", "15:00", "17:00", "Virtual", "Zoom"]]],
  ["F8P", "Humanismo y formación integral: el sentido de educar en la universidad", 30, 2.0, "Curso", "Presencial", [["2027-01-08", "09:00", "11:00", "Presencial", "Aula 6003 · Teocalli"]]],
  ["PS6P", "Laboratorio de soluciones: técnicas para manejar conflictos en el aula", 30, 2.0, "Curso", "Presencial", [["2027-01-08", "09:00", "11:00", "Presencial", "Aula 6004 · Teocalli"]]],
  ["T5V", "Gamificación en la educación: recomendaciones para introducirla en el aula", 50, 2.0, "Curso", "Virtual", [["2027-01-08", "12:00", "14:00", "Virtual", "Zoom"]]],
  ["P3V", "Retos y posibilidades del DUA en los materiales digitales", 50, 2.0, "Curso", "Virtual", [["2027-01-08", "12:00", "14:00", "Virtual", "Zoom"]]],
  ["T3P", "Conoce la nueva plataforma UVP Online", 30, 2.0, "Curso", "Presencial", [["2027-01-08", "15:00", "17:00", "Presencial", "Laboratorio de Cómputo 1 · Teocalli"]]],
  ["SO5P", "Prevención de la discriminación y promoción de la inclusión en el aula universitaria", 30, 2.0, "Curso", "Presencial", [["2027-01-08", "15:00", "17:00", "Presencial", "Aula 6104 · Teocalli"]]],
  ["SO3P", "Prevención del Burnout y Autocuidado: Reflexión entre Pares y Salud Ocupacional Docente", 30, 2.0, "Curso", "Presencial", [["2027-01-08", "15:00", "17:00", "Presencial", "Aula 6103 · Teocalli"]]],
  ["PS4P", "Neurociencia del aprendizaje y neuronas espejo: aplicaciones en la enseñanza universitaria.", 30, 3.0, "Taller", "Presencial", [["2027-01-11", "09:00", "12:00", "Presencial", "Aula 6004 · Teocalli"]]],
  ["F6P", "Repensar la enseñanza universitaria: hacia experiencias de aprendizaje significativo.", 30, 2.0, "Curso", "Presencial", [["2027-01-11", "09:00", "11:00", "Presencial", "Aula 6003 · Teocalli"]]],
  ["T7V", "Workspace, gestión de Aulas Virtuales y seguimiento del Aprendizaje", 50, 2.0, "Curso", "Virtual", [["2027-01-11", "12:00", "14:00", "Virtual", "Zoom"]]],
  ["PS2V", "Estrategias para disminuir las Barreras de Aprendizaje y Participación en la universidad", 50, 2.0, "Curso", "Virtual", [["2027-01-11", "15:00", "17:00", "Virtual", "Zoom"]]],
  ["SO2V", "Pedagogía de la esperanza, repensando la docencia desde otra mirada.", 50, 2.0, "Curso", "Virtual", [["2027-01-11", "15:00", "17:00", "Virtual", "Zoom"]]],
  ["E3V", "Terapias alternativas para especies de grande porte", 50, 3.0, "Curso", "Virtual", [["2027-01-11", "15:00", "18:00", "Virtual", "Zoom"]]],
  ["PS5P", "Incognita, ¿mi enseñanza docente es un ejemplo para mis estudiantes?", 30, 2.0, "Taller", "Presencial", [["2027-01-12", "09:00", "11:00", "Presencial", "Aula 6104 · Teocalli"]]],
  ["PS3V", "Más allá de la etiqueta, comprendiendo a las personas neurodivergentes en el aula", 50, 2.0, "Curso", "Virtual", [["2027-01-12", "09:00", "11:00", "Virtual", "Zoom"]]],
  ["SO1V", "Introducción a los DH y perspectiva de género para su aplicación en los espacios universitarios", 50, 2.0, "Curso", "Virtual", [["2027-01-12", "12:00", "14:00", "Virtual", "Zoom"]]],
  ["P4P", "Aprendizaje basado en juegos, rol y narrativa: escape rooms, simulaciones y juegos de mesa educativos", 30, 3.0, "Taller", "Presencial", [["2027-01-12", "15:00", "18:00", "Presencial", "Ágora · Teocalli"]]],
  ["T4P", "Diseñar con IA, no con prompts: taller de producción de materiales de clase", 30, 3.0, "Taller", "Presencial", [["2027-01-12", "15:00", "18:00", "Presencial", "Laboratorio de Cómputo 1 · Teocalli"]]],
  ["PS7V", "La aplicación de los principios Montessori en educación superior", 50, 2.0, "Curso", "Virtual", [["2027-01-13", "09:00", "11:00", "Virtual", "Zoom"]]],
  ["F7P", "¿Realmente promovemos el pensamiento crítico? La pregunta como estrategia para promover el pensamiento crítico.", 30, 3.0, "Taller", "Presencial", [["2027-01-13", "09:00", "12:00", "Presencial", "Aula 6003 · Teocalli"]]],
  ["TP11V", "Conoce la nueva plataforma UVP Online", 50, 2.0, "Curso", "Virtual", [["2027-01-13", "12:00", "14:00", "Virtual", "Zoom"]]],
  ["E4V", "Diseño de casos clínicos para la enseñanza de Nutrición", 50, 3.0, "Curso", "Virtual", [["2027-01-13", "15:00", "18:00", "Virtual", "Zoom"]]],
  ["P9P", "Estrategias para la enseñanza y el aprendizaje en el área de la salud", 30, 2.0, "Curso", "Presencial", [["2027-01-14", "09:00", "11:00", "Presencial", "Aula 6104 · Teocalli"]]],
  ["T10P", "Programación Asistida con IA", 15, 3.0, "Curso", "Presencial", [["2027-01-14", "09:00", "12:00", "Presencial", "Aula móvil 6301 · Teocalli"]]],
  ["P7P", "Teatro aplicado e improvisación para la docencia: voz, escucha y presencia", 20, 3.0, "Taller", "Presencial", [["2027-01-14", "15:00", "18:00", "Presencial", "Ágora · Teocalli"]]],
  ["D6V", "El uso responsable de la IA en estudiantes", 50, 2.0, "Curso", "Virtual", [["2027-01-15", "09:00", "11:00", "Virtual", "Zoom"]]],
  ["P8P", "Metodologías activas para grupos numerosos", 30, 3.0, "Taller", "Presencial", [["2027-01-15", "09:00", "12:00", "Presencial", "Aula 6003 · Teocalli"]]],
  ["TA2P", "Narrativa de ideas y argumentos", 30, 3.0, "Curso", "Presencial", [["2027-01-15", "09:00", "12:00", "Presencial", "Aula 6004 · Teocalli"]]],
  ["PS8V", "Inteligencia emocional y autorregulación en la práctica docente", 50, 2.0, "Curso", "Virtual", [["2027-01-15", "12:00", "14:00", "Virtual", "Zoom"]]],
  ["G2V", "Protocolos de seguridad y actuación ante emergencias de la UVP", 50, 2.0, "Curso", "Virtual", [["2027-01-15", "12:00", "14:00", "Virtual", "Zoom"]]],
  ["D7P", "Enfoque de competencias en el proceso enseñanza-aprendizaje", 30, 2.0, "Curso", "Presencial", [["2027-01-15", "15:00", "17:00", "Presencial", "Aula 6105 · Teocalli"]]],
  ["TA1P", "Genially en Acción micrositios e Imágenes Interactivas", 30, 2.0, "Curso", "Presencial", [["2027-01-15", "15:00", "17:00", "Presencial", "Aula 6104 · Teocalli"]]],
  ["B1O", "Certificado Tlamatini", 50, 0, "Curso", "Online (plataforma)", []],
  ["T5P", "Estrategias para evitar el IAgiarismo", 50, 3.0, "Curso", "Online (plataforma)", []]
];

/* ===================== ENTRADAS WEB ===================== */
function doGet(e) {
  const p = (e && e.parameter) || {};
  const callback = String(p.callback || "");
  if (!/^[A-Za-z_$][A-Za-z0-9_$]*$/.test(callback)) {
    return ContentService.createTextOutput("Callback JSONP inválido.").setMimeType(ContentService.MimeType.TEXT);
  }
  let data;
  try {
    const action = String(p.action || "stats");
    if (action === "config") data = getPublicConfig();
    else if (action === "codigo") data = checkCourseCode(p.curso, p.codigo);
    else if (action === "verificar") data = verifyFolio(p.folio);
    else data = getPublicStats();
  } catch (error) {
    console.error("Consulta fallida: " + error.message);
    data = { ok: false, message: "Servicio no disponible en este momento." };
  }
  return ContentService.createTextOutput(callback + "(" + JSON.stringify(data) + ");")
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function doPost(e) {
  let payload = {};
  try {
    if (!e || !e.parameter || !e.parameter.payload) throw new Error("No se recibieron los datos del formulario.");
    payload = JSON.parse(e.parameter.payload);
    let result;
    if (payload.kind === "constancia") result = issueCertificate(payload);
    else if (payload.kind === "redescarga") result = redownloadCertificate(payload);
    else if (payload.kind === "miAgenda") result = myAgenda(payload);
    else if (payload.kind === "admin") result = handleAdmin(payload);
    else result = saveRegistration(payload);
    return responsePage(result, payload.origin);
  } catch (error) {
    console.error("Solicitud fallida: " + error.message);
    return responsePage({ type: resultType(payload.kind), requestId: payload.requestId || "", ok: false,
      message: error.message || "No fue posible completar la solicitud." }, payload.origin);
  }
}

function resultType(kind) {
  if (kind === "admin") return "uvp-admin-result";
  if (kind === "constancia" || kind === "redescarga") return "uvp-constancia-result";
  if (kind === "miAgenda") return "uvp-agenda-result";
  return "uvp-registration-result";
}

/* La respuesta viaja al sitio por postMessage; window.top alcanza la página aunque Google la envuelva en otro iframe. */
function responsePage(result, origin) {
  result.type = result.type || "uvp-registration-result";
  const target = isAllowedOrigin(origin) ? origin : "*";
  if (target === "*" && result.type !== "uvp-registration-result") {
    result = { type: result.type, requestId: result.requestId, ok: false, message: "Abre el sitio desde su dirección publicada." };
  }
  const serialized = JSON.stringify(result).replace(/</g, "\\u003c");
  const html = '<!doctype html><meta charset="utf-8"><script>(window.top||window.parent).postMessage(' +
    serialized + ', ' + JSON.stringify(target) + ');</script>';
  return HtmlService.createHtmlOutput(html).setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function isAllowedOrigin(origin) {
  const o = String(origin || "");
  return /^https:\/\/[a-z0-9-]+\.github\.io$/i.test(o) || /^http:\/\/(localhost|127\.0\.0\.1)(:\d+)?$/.test(o) ||
    (SITE_URL.indexOf("http") === 0 && o.length > 8 && SITE_URL.indexOf(o) === 0);
}

function getPublicConfig() {
  return { ok: true, inscripciones: REGISTRATION_OPEN, constancias: isCertificateWindowOpen(new Date()), apertura: CERT_OPEN, cierre: CERT_CLOSE };
}

/* ===================== MENÚ DE LA HOJA ===================== */
function onOpen() {
  SpreadsheetApp.getUi().createMenu("Jornada UVP")
    .addItem("Configurar clave del panel administrativo", "configurarClaveAdmin")
    .addSeparator()
    .addItem("Crear códigos para cursos sin código", "generarCodigosFaltantes")
    .addItem("Escribir enlaces QR de cada código", "escribirEnlacesQR")
    .addSeparator()
    .addItem("Enviar enlaces de Zoom pendientes", "enviarEnlacesZoom")
    .addItem("Activar envío diario de enlaces de Zoom (7:00)", "activarEnvioDiarioZoom")
    .addToUi();
}

function authorizeServices() {
  getRegistrationSheet();
  getCodesSheet();
  getZoomSheet();
  getZoomLog();
  getAttendanceSheet();
  getCertificateSheet();
  MailApp.getRemainingDailyQuota();
  ScriptApp.getProjectTriggers();
  const me = Session.getEffectiveUser().getEmail();
  if (me && me.toLowerCase() !== CONTACT_EMAIL.toLowerCase()) {
    console.warn("Los correos saldrán desde " + me + ". Para que salgan desde " + CONTACT_EMAIL + ", publica el script con esa cuenta.");
  }
  console.log("Listo. Cursos en OFFERINGS: " + OFFERINGS.length);
}

function configurarClaveAdmin() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt("Clave del panel administrativo", "Escribe una clave de al menos 10 caracteres. Compártela solo con coordinación.", ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const key = res.getResponseText().trim();
  if (key.length < 10) { ui.alert("La clave debe tener al menos 10 caracteres."); return; }
  PropertiesService.getScriptProperties().setProperty("ADMIN_KEY", key);
  ui.alert("Clave guardada. Úsala para entrar a admin.html en el sitio publicado.");
}

/* ===================== OFERTA ===================== */
function getCourseMap() {
  const map = {};
  OFFERINGS.forEach(function (r) {
    map[r[0]] = { id: r[0], title: r[1], capacity: Number(r[2]), hours: Number(r[3]), type: r[4], modality: r[5],
      meetings: (r[6] || []).map(function (m) { return { date: m[0], start: m[1], end: m[2], modality: m[3], room: m[4] }; }) };
  });
  return map;
}

function toMinutes(t) { const p = String(t).split(":"); return Number(p[0]) * 60 + Number(p[1] || 0); }

function validateNoOverlaps(ids, courses) {
  const slots = [];
  ids.forEach(function (id) {
    courses[id].meetings.forEach(function (m) { slots.push({ id: id, date: m.date, a: toMinutes(m.start), b: toMinutes(m.end) }); });
  });
  for (let i = 0; i < slots.length; i++) {
    for (let j = i + 1; j < slots.length; j++) {
      const x = slots[i], y = slots[j];
      if (x.id !== y.id && x.date === y.date && x.a < y.b && y.a < x.b) {
        throw new Error("«" + courses[x.id].title + "» y «" + courses[y.id].title + "» coinciden en horario el " + fmtIso(x.date) + ".");
      }
    }
  }
}

/* ===================== INSCRIPCIONES Y CUPOS ===================== */
function getRegistrationSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("Vincula este proyecto de Apps Script a la hoja de cálculo de la jornada.");
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight("bold");
    sheet.setFrozenRows(1);
    return sheet;
  }
  const current = sheet.getRange(1, 1, 1, HEADERS.length).getDisplayValues()[0];
  const ok = HEADERS.every(function (h, i) { return current[i] === h || current[i] === OLD_HEADER_NAMES[i]; });
  if (!ok) throw new Error("La fila 1 de la pestaña Inscripciones no coincide con los encabezados esperados.");
  if (current[11] !== HEADERS[11] || current[12] !== HEADERS[12]) sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  return sheet;
}

function readRegistrations() {
  const sheet = getRegistrationSheet();
  const last = sheet.getLastRow();
  return last > 1 ? sheet.getRange(2, 1, last - 1, HEADERS.length).getValues() : [];
}

function computeStats() {
  const rows = readRegistrations();
  const courses = getCourseMap();
  const counts = {};
  Object.keys(courses).forEach(function (id) { counts[id] = 0; });
  const people = {};
  rows.forEach(function (row) {
    const key = normalizeKey(row[11]) || String(row[3]).toLowerCase();
    if (key) people[key] = true;
    parseIds(row[12]).forEach(function (id) { if (counts.hasOwnProperty(id)) counts[id] += 1; });
  });
  const byCourse = {};
  let capacity = 0, available = 0;
  Object.keys(courses).forEach(function (id) {
    const cap = courses[id].capacity;
    const left = Math.max(0, cap - counts[id]);
    capacity += cap; available += left;
    byCourse[id] = { inscritos: counts[id], capacidad: cap, disponibles: left };
  });
  return { ok: true, totalInscritos: Object.keys(people).length, cuposProgramados: capacity, cuposDisponibles: available,
    byCourse: byCourse, actualizado: new Date().toISOString() };
}

/* Caché breve que se borra con cada inscripción: todas las secciones ven la misma cifra. */
function getPublicStats() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get("stats3");
  if (hit) return JSON.parse(hit);
  const stats = computeStats();
  cache.put("stats3", JSON.stringify(stats), STATS_CACHE_SECONDS);
  return stats;
}

function saveRegistration(payload) {
  if (!REGISTRATION_OPEN) throw new Error("El periodo de inscripción está cerrado.");
  if (!payload || typeof payload !== "object") throw new Error("Los datos recibidos no son válidos.");
  if (String(payload.website || "").trim()) throw new Error("No se pudo validar el formulario.");
  const fullName = cleanText(payload.fullName, 120, "nombre");
  const email = cleanText(payload.email, 160, "correo");
  const matricula = cleanText(payload.matricula, 50, "matrícula");
  const campus = cleanText(payload.campus, 80, "plantel");
  const division = cleanText(payload.division, 120, "división");
  const personType = cleanText(payload.personType, 120, "tipo de personal");
  const academicLevel = cleanText(payload.academicLevel || "No imparto clase", 220, "nivel académico");
  const postgraduateLevel = cleanText(payload.postgraduateLevel || "No aplica", 100, "nivel de posgrado");
  const experience = cleanText(payload.experience, 60, "antigüedad");
  const programs = Array.isArray(payload.programs) ? payload.programs.map(function (p) { return cleanText(p, 160, "programa"); }) : [];
  const requestId = cleanText(payload.requestId, 80, "folio");
  const ids = Array.isArray(payload.courses) ? payload.courses.map(String) : [];
  if (!isInstitutionalEmail(email)) throw new Error("Escribe tu correo institucional (terminación @uvp.mx).");
  if (!payload.privacyConsent) throw new Error("Debes aceptar el aviso de uso de datos para continuar.");
  if (ids.length < MIN_COURSES) throw new Error("Elige al menos " + MIN_COURSES + " cursos.");
  if (new Set(ids).size !== ids.length) throw new Error("Hay cursos repetidos en tu selección.");
  const courses = getCourseMap();
  ids.forEach(function (id) { if (!courses[id]) throw new Error("La selección incluye un curso que ya no está en la oferta. Recarga la página."); });
  validateNoOverlaps(ids, courses);

  // El candado impide que dos personas ocupen a la vez el último lugar.
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const sheet = getRegistrationSheet();
    const rows = readRegistrations();
    const key = normalizeKey(matricula);
    const matches = [];
    rows.forEach(function (row, i) { if (normalizeKey(row[11]) === key) matches.push(i); });
    if (matches.length > 1) throw new Error("Hay registros repetidos para esta matrícula. Contacta a coordinación.");
    const existing = matches.length ? matches[0] : -1;
    if (existing >= 0 && String(rows[existing][1]) === requestId) {
      return { type: "uvp-registration-result", requestId: requestId, ok: true, message: "Tu inscripción ya estaba registrada.", stats: computeStats() };
    }
    const usage = {};
    ids.forEach(function (id) { usage[id] = 0; });
    rows.forEach(function (row, i) {
      if (i === existing) return;
      parseIds(row[12]).forEach(function (id) { if (usage.hasOwnProperty(id)) usage[id] += 1; });
    });
    const full = ids.filter(function (id) { return usage[id] >= courses[id].capacity; });
    if (full.length) {
      CacheService.getScriptCache().remove("stats3");
      return { type: "uvp-registration-result", requestId: requestId, ok: false, full: full, stats: computeStats(),
        message: "Se acaba de llenar: " + full.map(function (id) { return "«" + courses[id].title + "»"; }).join(", ") + ". Quítalo de tu selección y elige otro." };
    }
    const values = [new Date(), safeCellValue(requestId), safeCellValue(fullName), safeCellValue(email), safeCellValue(campus),
      safeCellValue(division), safeCellValue(personType), safeCellValue(academicLevel), safeCellValue(postgraduateLevel),
      safeCellValue(programs.join(" | ")), safeCellValue(experience), safeCellValue(matricula), JSON.stringify(ids), "Sí"];
    const target = existing >= 0 ? existing + 2 : sheet.getLastRow() + 1;
    sheet.getRange(target, 1, 1, HEADERS.length).setValues([values]);
    SpreadsheetApp.flush();
    CacheService.getScriptCache().remove("stats3");
    let note = "";
    try { sendAgendaEmail(email, fullName, ids, courses, existing >= 0 ? "update" : "new"); }
    catch (mailError) {
      console.error("Correo no enviado: " + mailError.message);
      note = " No se pudo enviar el correo de confirmación; escribe a " + CONTACT_EMAIL + ".";
    }
    return { type: "uvp-registration-result", requestId: requestId, ok: true, stats: computeStats(),
      message: (existing >= 0 ? "Tu inscripción se actualizó." : "Tu inscripción quedó registrada.") + " Revisa tu correo institucional." + note };
  } finally {
    lock.releaseLock();
  }
}

/* Mi agenda: con correo + matrícula muestra la inscripción y, si se pide, la reenvía con las ligas de Zoom. */
function myAgenda(payload) {
  const requestId = cleanText(payload.requestId, 80, "folio");
  const email = cleanText(payload.email, 160, "correo").toLowerCase();
  const key = normalizeKey(cleanText(payload.matricula, 50, "matrícula"));
  const base = { type: "uvp-agenda-result", requestId: requestId };
  const row = readRegistrations().filter(function (r) { return String(r[3]).trim().toLowerCase() === email && normalizeKey(r[11]) === key; })[0];
  if (!row) return Object.assign(base, { ok: false, message: "No encontramos una inscripción con ese correo y matrícula." });
  const courses = getCourseMap();
  const ids = parseIds(row[12]).filter(function (id) { return courses[id]; });
  let sent = false;
  if (payload.reenviar) {
    const cache = CacheService.getScriptCache();
    if (cache.get("resend-" + email)) return Object.assign(base, { ok: false, message: "Ya te reenviamos tu agenda hace unos minutos. Revisa tu correo (y la carpeta de spam)." });
    sendAgendaEmail(String(row[3]).trim(), String(row[2]), ids, courses, "resend");
    cache.put("resend-" + email, "1", 600);
    sent = true;
  }
  return Object.assign(base, { ok: true, nombre: String(row[2]), cursos: ids, reenviado: sent });
}

/* ===================== CORREOS ===================== */
function meetingLabel(m) { return fmtIso(m.date) + " · " + m.start + "–" + m.end + " h"; }

function placeHtml(m, zoom) {
  if (m.modality === "Virtual") {
    return zoom ? zoomHtml(zoom) : "<br><span style='color:#8a4a10'>La liga de Zoom te llegará a este correo antes de la sesión.</span>";
  }
  return "<br><strong>Lugar:</strong> " + escapeHtml(m.room) + roomFloor(m.room);
}

function roomFloor(room) {
  const r = String(room);
  if (/Kukulc/i.test(r)) return "";
  if (/móvil 63/i.test(r)) return " (cuarto piso)";
  if (/Laboratorio/i.test(r)) return " (tercer piso)";
  if (/61\d\d/.test(r)) return " (segundo piso)";
  if (/60\d\d|Ágora/i.test(r)) return " (primer piso)";
  return "";
}

function toUtcStamp(date, time) {
  return Utilities.formatDate(new Date(date + "T" + time + ":00-06:00"), "UTC", "yyyyMMdd'T'HHmmss'Z'");
}

function googleCalLink(title, m, location) {
  return "https://calendar.google.com/calendar/render?action=TEMPLATE&text=" + encodeURIComponent(title + " · Jornada UVP") +
    "&dates=" + toUtcStamp(m.date, m.start) + "/" + toUtcStamp(m.date, m.end) + "&location=" + encodeURIComponent(location) +
    "&details=" + encodeURIComponent("Jornada de Formación y Superación Docente UVP");
}

function buildIcs(ids, courses, zoom) {
  const stamp = Utilities.formatDate(new Date(), "UTC", "yyyyMMdd'T'HHmmss'Z'");
  const lines = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//UVP//Jornada de Formacion Docente//ES", "CALSCALE:GREGORIAN", "METHOD:PUBLISH"];
  ids.forEach(function (id) {
    const c = courses[id];
    c.meetings.forEach(function (m, i) {
      const z = (zoom[id] || {})[m.date];
      const loc = m.modality === "Virtual" ? (z ? z.link : "Zoom") : m.room + roomFloor(m.room);
      lines.push("BEGIN:VEVENT", "UID:" + id + "-" + m.date + "-" + i + "@jornada.uvp.mx", "DTSTAMP:" + stamp,
        "DTSTART:" + toUtcStamp(m.date, m.start), "DTEND:" + toUtcStamp(m.date, m.end),
        "SUMMARY:" + icsText(c.title), "LOCATION:" + icsText(loc),
        "DESCRIPTION:" + icsText("Jornada de Formación y Superación Docente UVP" + (z ? "\nZoom: " + z.link + (z.pass ? "\nCódigo de acceso: " + z.pass : "") : "")),
        "BEGIN:VALARM", "TRIGGER:-PT30M", "ACTION:DISPLAY", "DESCRIPTION:Recordatorio", "END:VALARM", "END:VEVENT");
    });
  });
  lines.push("END:VCALENDAR");
  return lines.join("\r\n");
}

function icsText(s) { return String(s).replace(/\\/g, "\\\\").replace(/;/g, "\\;").replace(/,/g, "\\,").replace(/\n/g, "\\n"); }

function sendAgendaEmail(email, fullName, ids, courses, mode) {
  const zoom = readZoomLinks();
  const sentZoom = [];
  const items = ids.map(function (id) {
    const c = courses[id];
    const meets = c.meetings.map(function (m) {
      const z = (zoom[id] || {})[m.date];
      if (z) sentZoom.push(id + "|" + m.date);
      const loc = m.modality === "Virtual" ? (z ? z.link : "Zoom") : m.room;
      return "<div style='margin:6px 0 10px'>" + escapeHtml(meetingLabel(m)) + placeHtml(m, z) +
        "<br><a href='" + googleCalLink(c.title, m, loc) + "' style='font-size:12px;color:#7425a5'>Agregar a Google Calendar</a></div>";
    }).join("");
    return "<li style='margin-bottom:14px'><strong>" + escapeHtml(c.title) + "</strong>" +
      (c.meetings.length > 1 ? "<br><em style='font-size:12px'>Curso de " + c.meetings.length + " sesiones: asiste a todas.</em>" : "") + meets + "</li>";
  }).join("");
  const subject = mode === "resend" ? "Tu agenda de la Jornada UVP" : (mode === "update" ? "Actualización de tu inscripción · Jornada UVP" : "Confirmación de inscripción · Jornada UVP");
  const intro = mode === "resend" ? "Te reenviamos tu agenda." : (mode === "update" ? "Tu selección se actualizó." : "Tu inscripción quedó registrada.");
  const html = "<div style='font-family:Arial,sans-serif;color:#1f1828;max-width:600px'>" +
    "<div style='background:linear-gradient(120deg,#2a0f40,#7425a5,#c41d65);color:#fff;padding:18px 22px;border-radius:14px'><h2 style='margin:0'>Jornada de Formación y Superación Docente</h2></div>" +
    "<p>Hola " + escapeHtml(fullName) + ":</p><p>" + intro + " Estos son tus cursos:</p><ul style='padding-left:18px'>" + items + "</ul>" +
    "<p>Adjuntamos el archivo <strong>jornada-uvp.ics</strong>: ábrelo para agregar todas tus sesiones a tu calendario.</p>" +
    "<p style='background:#fff5e3;padding:12px;border-radius:10px'>Para obtener tu constancia deberás permanecer hasta que finalice el curso, ya que al cierre se compartirá un código QR y únicamente respondiéndolo podrás tramitarla.</p>" +
    "<p>Dudas: " + CONTACT_EMAIL + " · " + CONTACT_PHONE + "</p></div>";
  const plain = "Hola " + fullName + ":\n\n" + intro + "\n\n" + ids.map(function (id) {
    return courses[id].title + "\n" + courses[id].meetings.map(function (m) { return "  " + meetingLabel(m) + " · " + m.room; }).join("\n");
  }).join("\n\n") + "\n\nDudas: " + CONTACT_EMAIL + " · " + CONTACT_PHONE;
  const ics = Utilities.newBlob(buildIcs(ids, courses, zoom), "text/calendar", "jornada-uvp.ics");
  sendMail({ to: email, subject: subject, body: plain, htmlBody: html, attachments: [ics] });
  logZoomSent(email, sentZoom);
}

function sendMail(opts) {
  opts.name = "Jornada de Formación Docente UVP";
  opts.replyTo = CONTACT_EMAIL;
  MailApp.sendEmail(opts);
}

/* ===================== ENLACES DE ZOOM ===================== */
function getZoomSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(ZOOM_SHEET);
  if (!sheet) sheet = ss.insertSheet(ZOOM_SHEET);
  const first = sheet.getLastRow() ? sheet.getRange(1, 1, 1, ZOOM_HEADERS.length).getDisplayValues()[0] : [];
  if (first[0] !== ZOOM_HEADERS[0] || first[1] !== ZOOM_HEADERS[1]) {
    sheet.clear();
    sheet.getRange(1, 1, 1, ZOOM_HEADERS.length).setValues([ZOOM_HEADERS]).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function readZoomLinks() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ZOOM_SHEET);
  const map = {};
  if (!sheet || sheet.getLastRow() < 2) return map;
  sheet.getRange(2, 1, sheet.getLastRow() - 1, ZOOM_HEADERS.length).getDisplayValues().forEach(function (r) {
    const link = String(r[4]).trim();
    if (!/^https:\/\//i.test(link)) return;
    const id = String(r[0]).trim();
    map[id] = map[id] || {};
    map[id][normalizeDate(r[1])] = { link: link, meetingId: String(r[5]).trim(), pass: String(r[6]).trim(), sala: String(r[7]).trim() };
  });
  return map;
}

function normalizeDate(v) {
  const s = String(v).trim();
  let m = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[0];
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/);
  return m ? m[3] + "-" + ("0" + m[2]).slice(-2) + "-" + ("0" + m[1]).slice(-2) : s;
}

function zoomHtml(z) {
  return "<br><a href='" + escapeHtml(z.link) + "' style='display:inline-block;margin-top:6px;background:#2d8cff;color:#fff;padding:8px 14px;border-radius:999px;text-decoration:none;font-weight:bold'>Entrar a Zoom</a>" +
    (z.meetingId ? "<br><span style='font-size:13px'>ID de reunión: " + escapeHtml(z.meetingId) + "</span>" : "") +
    (z.pass ? "<br><span style='font-size:13px'>Código de acceso: " + escapeHtml(z.pass) + "</span>" : "");
}

function getZoomLog() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(ZOOM_LOG_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(ZOOM_LOG_SHEET);
    sheet.getRange(1, 1, 1, 3).setValues([["Fecha de envío", "Correo", "Curso|Fecha"]]).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function logZoomSent(email, keys) {
  if (!keys.length) return;
  const sheet = getZoomLog();
  const now = new Date();
  sheet.getRange(sheet.getLastRow() + 1, 1, keys.length, 3).setValues(keys.map(function (k) { return [now, email, k]; }));
}

/* Menú y activador diario: envía las ligas que cada inscrito aún no recibió. Nunca repite un envío. */
function enviarEnlacesZoom() {
  const zoom = readZoomLinks();
  if (!Object.keys(zoom).length) { toast("Todavía no hay ligas en la pestaña " + ZOOM_SHEET + "."); return; }
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const courses = getCourseMap();
    const log = getZoomLog();
    const sent = {};
    if (log.getLastRow() > 1) log.getRange(2, 2, log.getLastRow() - 1, 2).getValues().forEach(function (r) { sent[String(r[0]).toLowerCase() + "|" + r[1]] = true; });
    const today = Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd");
    let emails = 0;
    readRegistrations().forEach(function (row) {
      const email = String(row[3]).trim();
      if (!isInstitutionalEmail(email)) return;
      const items = [];
      parseIds(row[12]).forEach(function (id) {
        const c = courses[id];
        if (!c) return;
        c.meetings.forEach(function (m) {
          const z = (zoom[id] || {})[m.date];
          if (m.modality === "Virtual" && z && m.date >= today && !sent[email.toLowerCase() + "|" + id + "|" + m.date]) items.push({ c: c, m: m, z: z, key: id + "|" + m.date });
        });
      });
      if (!items.length || MailApp.getRemainingDailyQuota() < 1) return;
      const html = "<div style='font-family:Arial,sans-serif;color:#1f1828;max-width:560px'><h2 style='color:#4a176d'>Tus ligas de Zoom</h2>" +
        "<p>Hola " + escapeHtml(row[2]) + ":</p><ul>" + items.map(function (x) {
          return "<li style='margin-bottom:12px'><strong>" + escapeHtml(x.c.title) + "</strong><br>" + escapeHtml(meetingLabel(x.m)) + zoomHtml(x.z) + "</li>";
        }).join("") + "</ul><p style='background:#fff5e3;padding:12px;border-radius:10px'>Conéctate con tu nombre completo. Al cierre se compartirá un código QR: respóndelo para tramitar tu constancia.</p>" +
        "<p>Dudas: " + CONTACT_EMAIL + " · " + CONTACT_PHONE + "</p></div>";
      try {
        sendMail({ to: email, subject: "Ligas de Zoom de tus sesiones · Jornada UVP", htmlBody: html,
          body: items.map(function (x) { return x.c.title + " (" + meetingLabel(x.m) + "): " + x.z.link; }).join("\n") });
        logZoomSent(email, items.map(function (x) { return x.key; }));
        emails += 1;
      } catch (err) { console.error("Zoom no enviado a " + email + ": " + err.message); }
    });
    toast("Correos con ligas de Zoom enviados: " + emails + ".");
  } finally { lock.releaseLock(); }
}

function activarEnvioDiarioZoom() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === "enviarEnlacesZoom") ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger("enviarEnlacesZoom").timeBased().everyDays(1).atHour(7).inTimezone(TZ).create();
  toast("Listo: cada día a las 7:00 se enviarán las ligas de Zoom pendientes.");
}

/* ===================== CÓDIGOS DE CURSO (QR al cierre) ===================== */
function getCodesSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CODES_SHEET);
  if (!sheet) sheet = ss.insertSheet(CODES_SHEET);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, CODES_HEADERS.length).setValues([CODES_HEADERS]).setFontWeight("bold");
    sheet.setFrozenRows(1);
  } else if (sheet.getRange(1, 2).getDisplayValue() !== CODES_HEADERS[1]) {
    sheet.getRange(1, 1, 1, CODES_HEADERS.length).setValues([CODES_HEADERS]).setFontWeight("bold");
  }
  return sheet;
}

function readCodes() {
  const sheet = getCodesSheet();
  const last = sheet.getLastRow();
  if (last < 2) return [];
  return sheet.getRange(2, 1, last - 1, CODES_HEADERS.length).getValues().map(function (r, i) {
    return { row: i + 2, codigo: normalizeCode(r[0]), cursoId: String(r[1]).trim(), curso: String(r[2]), fecha: String(r[3]),
      horario: String(r[4]), horas: Number(r[5]), inicio: toDateValue(r[7]), cierre: toDateValue(r[8]),
      activo: String(r[9]).trim().toUpperCase() === "SI" };
  }).filter(function (c) { return c.codigo; });
}

function clasificar(course) {
  if (/certific/i.test(course.type)) return { tipo: "CERTIFICADO" };
  const h = Number(course.hours);
  if (h === 3) return { tipo: "TALLER" };
  if (h === 2 || (h >= 4 && h <= 12)) return { tipo: "CURSO" };
  return { tipo: "REVISIÓN" };
}

function plantillaPara(course) {
  const t = clasificar(course).tipo;
  if (t === "CERTIFICADO") return "certificado-ia-agentica.pdf";
  const last = course.meetings.length ? course.meetings[course.meetings.length - 1].date : Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd");
  return (last.slice(5, 7) === "12" ? "diciembre" : "enero") + "-" + (t === "TALLER" ? "taller" : "curso") + ".pdf";
}

function isCertificateWindowOpen(now) {
  if (CERT_OPEN && now.getTime() < new Date(CERT_OPEN).getTime()) return false;
  if (CERT_CLOSE && now.getTime() > new Date(CERT_CLOSE).getTime()) return false;
  return true;
}

/* Valida que el código (el del QR proyectado al cierre) corresponda al curso elegido y esté vigente. */
function checkCourseCode(cursoId, codigo) {
  const code = normalizeCode(codigo);
  const id = String(cursoId || "").trim();
  if (!isCertificateWindowOpen(new Date())) return { ok: false, message: "La emisión de constancias no está abierta en este momento." };
  if (!code) return { ok: false, message: "Escribe el código que se compartió al cierre del curso." };
  const found = readCodes().filter(function (c) { return c.codigo === code; })[0];
  if (!found) return { ok: false, message: "El código no es válido. Revísalo o vuelve a escanear el QR." };
  if (id && found.cursoId !== id) return { ok: false, message: "Ese código pertenece a otro curso. Revisa el curso que elegiste." };
  if (!found.activo) return { ok: false, message: "Este código está desactivado. Contacta a coordinación." };
  const now = new Date();
  if (found.inicio && now < found.inicio) return { ok: false, message: "Podrás generar esta constancia a partir del " + fmtDateTime(found.inicio) + ", al terminar el curso." };
  if (found.cierre && now > found.cierre) return { ok: false, message: "El plazo para generar esta constancia terminó el " + fmtDateTime(found.cierre) + "." };
  const course = getCourseMap()[found.cursoId];
  if (!course) return { ok: false, message: "El curso de este código ya no está en la oferta. Contacta a coordinación." };
  if (clasificar(course).tipo === "REVISIÓN") return { ok: false, message: "Esta actividad requiere revisión administrativa antes de emitir constancia. Contacta a coordinación." };
  return { ok: true, codigo: code, cursoId: course.id, curso: course.title, horas: course.hours, fechas: course.meetings.map(function (m) { return m.date; }) };
}

function newCode(used) {
  const alphabet = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789";
  let code;
  do { code = ""; for (let i = 0; i < 6; i++) code += alphabet.charAt(Math.floor(Math.random() * alphabet.length)); } while (used[code]);
  used[code] = true;
  return code;
}

function generarCodigosFaltantes() {
  const sheet = getCodesSheet();
  const codes = readCodes();
  const used = {}, has = {};
  codes.forEach(function (c) { used[c.codigo] = true; has[c.cursoId] = true; });
  const courses = getCourseMap();
  const rows = [];
  OFFERINGS.forEach(function (r) {
    if (has[r[0]]) return;
    const course = courses[r[0]];
    const last = course.meetings[course.meetings.length - 1];
    rows.push([newCode(used), r[0], r[1], course.meetings.map(function (m) { return m.date; }).join(" y ") || "Autogestivo",
      last ? last.start + "-" + last.end : "Autogestivo", r[3] || "", clasificar(course).tipo, last ? last.date + " " + last.start : "", "", "SI"]);
  });
  if (rows.length) sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, CODES_HEADERS.length).setValues(rows);
  toast("Códigos nuevos: " + rows.length + ".");
}

function escribirEnlacesQR() {
  if (!siteBase()) { toast("Primero escribe SITE_URL al inicio del código."); return; }
  const sheet = getCodesSheet();
  sheet.getRange(1, CODES_HEADERS.length + 1).setValue("Enlace para el QR").setFontWeight("bold");
  readCodes().forEach(function (c) { sheet.getRange(c.row, CODES_HEADERS.length + 1).setValue(siteBase() + "?constancia=" + c.codigo); });
  toast("Enlaces escritos. También puedes imprimir los QR desde admin.html.");
}

/* ===================== ASISTENCIA (opcional) ===================== */
function getAttendanceSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(ATT_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(ATT_SHEET);
    sheet.getRange(1, 1, 1, 3).setValues([["Curso ID", "Matrícula", "Nombre"]]).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function attendanceFor(cursoId) {
  const sheet = getAttendanceSheet();
  if (sheet.getLastRow() < 2) return null;
  const list = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues()
    .filter(function (r) { return String(r[0]).trim() === cursoId; }).map(function (r) { return normalizeKey(r[1]); });
  return list.length ? list : null;
}

/* ===================== CONSTANCIAS ===================== */
function getCertificateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CERT_SHEET);
  if (sheet && sheet.getLastRow() > 0 && sheet.getRange(1, 4).getDisplayValue() !== CERT_HEADERS[3]) {
    sheet.setName(CERT_SHEET + " (versión anterior)");   // la estructura cambió: se conserva la hoja vieja
    sheet = null;
  }
  if (!sheet) sheet = ss.insertSheet(CERT_SHEET);
  if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, CERT_HEADERS.length).setValues([CERT_HEADERS]).setFontWeight("bold");
    sheet.setFrozenRows(1);
    const rule = SpreadsheetApp.newDataValidation().requireValueInList([CERT_OK, CERT_REVOKED], true).build();
    sheet.getRange(2, C.estatus + 1, 3000, 1).setDataValidation(rule);
  }
  return sheet;
}

function readCertificateRows(sheet) {
  const last = sheet.getLastRow();
  if (last < 2) return [];
  return sheet.getRange(2, 1, last - 1, CERT_HEADERS.length).getValues().map(function (r, i) {
    return { row: i + 2, registro: r[C.fecha], folio: String(r[C.folio]), nombre: String(r[C.nombre]), matricula: normalizeKey(r[C.matricula]),
      matriculaTexto: String(r[C.matricula]), codigo: String(r[C.codigo]), cursoId: String(r[C.cursoId]), curso: String(r[C.curso]),
      fechas: String(r[C.fechas]), horario: String(r[C.horario]), horas: Number(r[C.horas]), tipo: String(r[C.tipo]),
      plantilla: String(r[C.plantilla]), estatus: String(r[C.estatus]).trim(), emision: r[C.emision], inscrito: String(r[C.inscrito]),
      respuestas: [r[C.r1], r[C.r2], r[C.r3], r[C.r4]].map(String), comentario: String(r[C.comentario] || ""),
      descargas: Number(r[C.descargas]) || 0, historial: String(r[C.historial] || "") };
  });
}

function newFolio(rows) {
  const used = {};
  rows.forEach(function (r) { used[r.folio] = true; });
  let folio;
  do { folio = FOLIO_PREFIX + "-" + Utilities.getUuid().replace(/-/g, "").slice(0, 8).toUpperCase(); } while (used[folio]);
  return folio;
}

function addHistory(sheet, row, text) {
  const cell = sheet.getRange(row, C.historial + 1);
  const prev = String(cell.getValue() || "");
  const line = Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd HH:mm") + " · " + text;
  cell.setValue(prev ? prev + "\n" + line : line);
}

function certificatePayload(r, course) {
  const c = course || getCourseMap()[r.cursoId] || { meetings: [] };
  return { folio: r.folio, nombre: r.nombre, curso: r.curso, cursoId: r.cursoId, horas: r.horas, tipo: r.tipo, plantilla: r.plantilla,
    fechas: c.meetings.map(function (m) { return m.date; }), horario: r.horario, emision: formatIsoDate(r.emision || new Date()) };
}

/* Paso 1 + Paso 2: datos, código del curso y encuesta → emisión inmediata. Una sola constancia por matrícula y curso. */
function issueCertificate(payload) {
  if (String(payload.website || "").trim()) throw new Error("No se pudo validar el formulario.");
  const requestId = cleanText(payload.requestId, 80, "folio");
  const nombre = cleanText(payload.nombre, 120, "nombre");
  const matricula = cleanText(payload.matricula, 50, "matrícula");
  const cursoId = cleanText(payload.cursoId, 20, "curso");
  const answers = [payload.r1, payload.r2, payload.r3, payload.r4].map(String);
  if (answers.some(function (a) { return LIKERT.indexOf(a) < 0; })) throw new Error("Responde los cuatro reactivos de la encuesta.");
  const comentario = String(payload.comentario || "").trim().slice(0, 500);
  const base = { type: "uvp-constancia-result", requestId: requestId };

  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const access = checkCourseCode(cursoId, payload.codigo);
    if (!access.ok) throw new Error(access.message);
    const key = normalizeKey(matricula);
    const att = attendanceFor(cursoId);
    if ((att || REQUIRE_ATTENDANCE_LIST) && (!att || att.indexOf(key) < 0)) {
      throw new Error("Tu matrícula no aparece en la lista de asistencia de este curso. Escribe a " + CONTACT_EMAIL + ".");
    }
    const sheet = getCertificateSheet();
    const rows = readCertificateRows(sheet);
    const course = getCourseMap()[cursoId];
    const dup = rows.filter(function (r) { return r.matricula === key && r.cursoId === cursoId; })[0];
    if (dup) {
      if (dup.estatus !== CERT_OK) return Object.assign(base, { ok: false, message: "Tu constancia de este curso fue revocada. Escribe a " + CONTACT_EMAIL + "." });
      sheet.getRange(dup.row, C.descargas + 1).setValue(dup.descargas + 1);
      sheet.getRange(dup.row, C.ultima + 1).setValue(new Date());
      addHistory(sheet, dup.row, "Intento de nueva emisión: se entregó la misma constancia");
      return Object.assign(base, { ok: true, duplicado: true, constancia: certificatePayload(dup, course),
        message: "Ya habías generado esta constancia. Te entregamos la misma, con el nombre registrado originalmente." });
    }
    const inscrito = readRegistrations().some(function (r) { return normalizeKey(r[11]) === key && parseIds(r[12]).indexOf(cursoId) >= 0; });
    const folio = newFolio(rows);
    const last = course.meetings[course.meetings.length - 1];
    const emision = last ? new Date(last.date + "T12:00:00-06:00") : new Date();
    const row = [new Date(), folio, safeCellValue(nombre), safeCellValue(matricula), access.codigo, cursoId, course.title,
      course.meetings.map(function (m) { return m.date; }).join(" y ") || "Autogestivo", last ? last.start + "-" + last.end : "Autogestivo",
      course.hours, clasificar(course).tipo, plantillaPara(course), CERT_OK, emision, inscrito ? "Sí" : "No"]
      .concat(answers).concat([safeCellValue(comentario), 1, new Date(), Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd HH:mm") + " · Emitida desde el sitio"]);
    sheet.appendRow(row);
    SpreadsheetApp.flush();
    const r = readCertificateRows(sheet).filter(function (x) { return x.folio === folio; })[0];
    return Object.assign(base, { ok: true, constancia: certificatePayload(r, course), message: "Tu constancia está lista." });
  } finally {
    lock.releaseLock();
  }
}

/* Volver a descargar: matrícula + curso (o folio). Entrega exactamente la constancia emitida, sin repetir la encuesta. */
function redownloadCertificate(payload) {
  const requestId = cleanText(payload.requestId, 80, "folio");
  const key = normalizeKey(cleanText(payload.matricula, 50, "matrícula"));
  const cursoId = String(payload.cursoId || "").trim();
  const folio = String(payload.folio || "").trim().toUpperCase();
  const base = { type: "uvp-constancia-result", requestId: requestId };
  const sheet = getCertificateSheet();
  const mine = readCertificateRows(sheet).filter(function (r) { return r.matricula === key && r.estatus === CERT_OK; });
  if (!mine.length) return Object.assign(base, { ok: false, message: "No hay constancias emitidas con esa matrícula." });
  const chosen = mine.filter(function (r) { return (folio && r.folio.toUpperCase() === folio) || (cursoId && r.cursoId === cursoId); })[0];
  if (!chosen) {
    return Object.assign(base, { ok: true, lista: mine.map(function (r) { return { cursoId: r.cursoId, curso: r.curso, folio: r.folio }; }),
      message: "Elige la constancia que quieres descargar." });
  }
  sheet.getRange(chosen.row, C.descargas + 1).setValue(chosen.descargas + 1);
  sheet.getRange(chosen.row, C.ultima + 1).setValue(new Date());
  addHistory(sheet, chosen.row, "Re-descarga");
  return Object.assign(base, { ok: true, constancia: certificatePayload(chosen) });
}

function verifyFolio(folio) {
  const f = String(folio || "").trim().toUpperCase();
  if (!/^[A-Z0-9-]{8,40}$/.test(f)) return { ok: false, message: "Folio no válido." };
  const r = readCertificateRows(getCertificateSheet()).filter(function (x) { return x.folio.toUpperCase() === f; })[0];
  if (!r || r.estatus !== CERT_OK) return { ok: true, valida: false, message: "No existe una constancia vigente con ese folio." };
  return { ok: true, valida: true, folio: r.folio, nombre: r.nombre, curso: r.curso, horas: r.horas, fechas: r.fechas, emision: formatIsoDate(r.emision) };
}

/* ===================== PANEL ADMINISTRATIVO ===================== */
function handleAdmin(payload) {
  const requestId = cleanText(payload.requestId, 80, "folio");
  const base = { type: "uvp-admin-result", requestId: requestId };
  checkAdminKey(payload.key);
  const op = String(payload.op || "");
  const courses = getCourseMap();

  if (op === "resumen") {
    const stats = computeStats();
    const certs = readCertificateRows(getCertificateSheet());
    const per = {};
    certs.forEach(function (r) {
      const p = per[r.cursoId] = per[r.cursoId] || { emitidas: 0, revocadas: 0, likert: [[0, 0, 0, 0], [0, 0, 0, 0], [0, 0, 0, 0], [0, 0, 0, 0]] };
      if (r.estatus === CERT_OK) p.emitidas += 1; else p.revocadas += 1;
      r.respuestas.forEach(function (a, i) { const k = LIKERT.indexOf(a); if (k >= 0) p.likert[i][k] += 1; });
    });
    return Object.assign(base, { ok: true, stats: stats, ventana: getPublicConfig(), likert: LIKERT,
      cursos: Object.keys(courses).map(function (id) { return Object.assign({}, courses[id], stats.byCourse[id], { cert: per[id] || null }); }),
      codigos: readCodes().map(function (c) {
        return { codigo: c.codigo, cursoId: c.cursoId, curso: c.curso, fecha: c.fecha, horario: c.horario, horas: c.horas,
          clasificacion: courses[c.cursoId] ? clasificar(courses[c.cursoId]).tipo : "REVISIÓN", activo: c.activo,
          inicio: c.inicio ? c.inicio.toISOString() : "", cierre: c.cierre ? c.cierre.toISOString() : "", emitidas: (per[c.cursoId] || {}).emitidas || 0 };
      }),
      totales: { emitidas: certs.filter(function (r) { return r.estatus === CERT_OK; }).length, revocadas: certs.filter(function (r) { return r.estatus !== CERT_OK; }).length } });
  }

  if (op === "registros") {
    const id = String(payload.cursoId || "");
    const rows = readCertificateRows(getCertificateSheet()).filter(function (r) { return !id || r.cursoId === id; });
    return Object.assign(base, { ok: true, registros: rows.map(function (r) {
      return { folio: r.folio, registro: r.registro ? new Date(r.registro).toISOString() : "", nombre: r.nombre, matricula: r.matriculaTexto,
        cursoId: r.cursoId, curso: r.curso, fechas: r.fechas, horas: r.horas, tipo: r.tipo, estatus: r.estatus, inscrito: r.inscrito,
        emision: formatIsoDate(r.emision), descargas: r.descargas, respuestas: r.respuestas, comentario: r.comentario, historial: r.historial };
    }) });
  }

  if (op === "estatus") {
    const estatus = String(payload.estatus || "");
    if ([CERT_OK, CERT_REVOKED].indexOf(estatus) < 0) throw new Error("Estatus no válido.");
    const folios = (payload.folios || []).map(String);
    const sheet = getCertificateSheet();
    let n = 0;
    readCertificateRows(sheet).forEach(function (r) {
      if (folios.indexOf(r.folio) < 0 || r.estatus === estatus) return;
      sheet.getRange(r.row, C.estatus + 1).setValue(estatus);
      addHistory(sheet, r.row, (estatus === CERT_OK ? "Restablecida" : "Revocada") + " (panel)" + (payload.nota ? " · " + String(payload.nota).slice(0, 140) : ""));
      n += 1;
    });
    return Object.assign(base, { ok: true, message: "Registros actualizados: " + n + "." });
  }

  if (op === "corregir") {
    const folio = String(payload.folio || "");
    const nombre = cleanText(payload.nombre, 120, "nombre");
    const sheet = getCertificateSheet();
    const r = readCertificateRows(sheet).filter(function (x) { return x.folio === folio; })[0];
    if (!r) throw new Error("No existe ese folio.");
    sheet.getRange(r.row, C.nombre + 1).setValue(safeCellValue(nombre));
    addHistory(sheet, r.row, "Corrección autorizada de nombre: «" + r.nombre + "» → «" + nombre + "»");
    return Object.assign(base, { ok: true, message: "Nombre corregido. La próxima descarga usará el nombre nuevo." });
  }

  if (op === "codigo") {
    const lock = LockService.getScriptLock();
    lock.waitLock(25000);
    try {
      const sheet = getCodesSheet();
      const codes = readCodes();
      const code = normalizeCode(payload.codigo || "");
      const target = codes.filter(function (c) { return c.codigo === code; })[0];
      const used = {}; codes.forEach(function (c) { used[c.codigo] = true; });
      if (payload.accion === "nuevo") {
        const c = courses[String(payload.cursoId || "")];
        if (!c) throw new Error("Elige un curso de la oferta.");
        const nuevo = newCode(used);
        const last = c.meetings[c.meetings.length - 1];
        sheet.appendRow([nuevo, c.id, c.title, c.meetings.map(function (m) { return m.date; }).join(" y ") || "Autogestivo",
          last ? last.start + "-" + last.end : "Autogestivo", c.hours, clasificar(c).tipo, payload.inicio ? new Date(payload.inicio) : "", payload.cierre ? new Date(payload.cierre) : "", "SI"]);
        return Object.assign(base, { ok: true, codigo: nuevo, message: "Código creado: " + nuevo });
      }
      if (!target) throw new Error("No existe ese código.");
      if (payload.accion === "regenerar") {
        const nuevo = newCode(used);
        sheet.getRange(target.row, 1).setValue(nuevo);
        return Object.assign(base, { ok: true, codigo: nuevo, message: "Código reemplazado. El anterior (" + code + ") ya no funciona." });
      }
      sheet.getRange(target.row, 10).setValue(payload.activo ? "SI" : "NO");
      sheet.getRange(target.row, 8).setValue(payload.inicio ? new Date(payload.inicio) : "");
      sheet.getRange(target.row, 9).setValue(payload.cierre ? new Date(payload.cierre) : "");
      return Object.assign(base, { ok: true, message: "Código " + code + " actualizado." });
    } finally { lock.releaseLock(); }
  }

  if (op === "lote") {
    const id = String(payload.cursoId || "");
    const rows = readCertificateRows(getCertificateSheet()).filter(function (r) { return r.cursoId === id && r.estatus === CERT_OK; });
    return Object.assign(base, { ok: true, constancias: rows.map(function (r) { return certificatePayload(r, courses[id]); }) });
  }

  throw new Error("Operación no reconocida.");
}

function checkAdminKey(key) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get("admin-fails") || 0);
  if (fails >= 8) throw new Error("Demasiados intentos. Espera 15 minutos.");
  const real = PropertiesService.getScriptProperties().getProperty("ADMIN_KEY");
  if (!real) throw new Error("Configura la clave del panel desde el menú Jornada UVP de la hoja.");
  if (String(key || "") !== real) { cache.put("admin-fails", String(fails + 1), 900); throw new Error("Clave incorrecta."); }
}

/* ===================== UTILIDADES ===================== */
function siteBase() { return SITE_URL.indexOf("http") === 0 ? SITE_URL.replace(/index\.html$/, "").replace(/\/?$/, "/") : ""; }
function toast(msg) { try { SpreadsheetApp.getActiveSpreadsheet().toast(msg, "Jornada UVP", 8); } catch (e) { /* sin interfaz */ } console.log(msg); }
function isInstitutionalEmail(v) { return /^[^\s@]+@([a-z0-9-]+\.)*uvp\.mx$/i.test(String(v || "").trim()); }
function normalizeCode(v) { return String(v == null ? "" : v).trim().toUpperCase().replace(/\s+/g, ""); }
function normalizeKey(v) { return String(v == null ? "" : v).trim().toUpperCase().replace(/\s+/g, ""); }
function fmtIso(iso) {
  const meses = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];
  const p = String(iso).split("-");
  return p.length === 3 ? Number(p[2]) + " de " + meses[Number(p[1]) - 1] + " de " + p[0] : String(iso);
}
function formatIsoDate(v) { return v instanceof Date ? Utilities.formatDate(v, TZ, "yyyy-MM-dd") : String(v == null ? "" : v).slice(0, 10); }
function fmtDateTime(d) { return Utilities.formatDate(d, TZ, "dd/MM/yyyy HH:mm"); }
function toDateValue(v) {
  if (v instanceof Date) return v;
  let t = String(v == null ? "" : v).trim();
  if (!t) return null;
  t = t.replace(" ", "T");
  if (/^\d{4}-\d{2}-\d{2}$/.test(t)) t += "T00:00";
  if (/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(t)) t += ":00";
  if (!/([zZ]|[+-]\d\d:?\d\d)$/.test(t)) t += "-06:00";
  const d = new Date(t);
  return isNaN(d.getTime()) ? null : d;
}
function cleanText(v, max, label) {
  const t = String(v == null ? "" : v).trim();
  if (!t || t.length > max) throw new Error("Revisa el campo " + label + ".");
  return t;
}
function safeCellValue(v) { const t = String(v == null ? "" : v).trim(); return /^[=+\-@]/.test(t) ? "'" + t : t; }
function parseIds(v) {
  if (!v) return [];
  try { const p = JSON.parse(String(v)); return Array.isArray(p) ? p.map(String) : []; } catch (e) { return []; }
}
function escapeHtml(v) {
  return String(v == null ? "" : v).replace(/[&<>"']/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]; });
}
