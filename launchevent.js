/*
 * launchevent.js — Smart Alert Handler: Aviso Horario Laboral
 * ============================================================
 * Se ejecuta cuando el usuario hace clic en "Enviar" en Outlook.
 *
 * Corre en DOS contextos de runtime:
 *   1. JavaScript runtime (Outlook Windows clásico): cargado directamente
 *   2. Browser runtime (Mac, Web, nuevo Windows): cargado desde commands.html
 *
 * RESTRICCIONES IMPORTANTES:
 *   - No usar import/export (incompatible con JS runtime de Windows clásico)
 *   - No usar Office.onReady() para el handler (no se invoca en JS runtime)
 *   - Office.actions.associate() DEBE estar al final del archivo (obligatorio)
 *
 * CONFIGURACIÓN ADMIN:
 *   Para cambiar el horario laboral, editar ADMIN_CONFIG y hacer push al repo.
 *   Los cambios se propagan automáticamente a todos los usuarios en minutos.
 */

// ─── CONFIGURACIÓN CENTRALIZADA (editar aquí para cambiar el horario) ─────────
var ADMIN_CONFIG = {
  startHour:   7,               // Hora de inicio de jornada (formato 24h): 7 = 07:00
  endHour:     19,              // Hora de fin de jornada (formato 24h): 19 = 19:00
  workingDays: [1, 2, 3, 4, 5] // Días laborables: 0=Dom, 1=Lun, 2=Mar, 3=Mié, 4=Jue, 5=Vie, 6=Sáb
};

// ─── FESTIVOS COLOMBIA 2026 ───────────────────────────────────────────────────
// Formato: "YYYY-MM-DD" (basado en Ley 51 de 1983 - Ley Emiliani)
// Los festivos se actualizan aquí; extender para años futuros si es necesario.
var COLOMBIA_HOLIDAYS_2026 = [
  "2026-01-01", // Año Nuevo (inamovible)
  "2026-01-12", // Reyes Magos (trasladado al lunes)
  "2026-03-23", // San José (trasladado al lunes)
  "2026-04-02", // Jueves Santo (inamovible)
  "2026-04-03", // Viernes Santo (inamovible)
  "2026-05-01", // Día del Trabajo (inamovible)
  "2026-05-18", // Ascensión del Señor (trasladado al lunes)
  "2026-06-08", // Corpus Christi (trasladado al lunes)
  "2026-06-15", // Sagrado Corazón de Jesús (trasladado al lunes)
  "2026-07-20", // Independencia de Colombia (inamovible)
  "2026-08-07", // Batalla de Boyacá (inamovible)
  "2026-08-17", // Asunción de la Virgen (trasladado al lunes)
  "2026-10-12", // Día de la Raza (trasladado al lunes)
  "2026-11-02", // Todos los Santos (trasladado al lunes)
  "2026-11-16", // Independencia de Cartagena (trasladado al lunes)
  "2026-12-08", // Inmaculada Concepción (inamovible)
  "2026-12-25"  // Navidad (inamovible)
];

// Helper: convierte Date a string "YYYY-MM-DD" en hora local del dispositivo
function toLocalDateString(date) {
  var y = date.getFullYear();
  var m = date.getMonth() + 1;
  var d = date.getDate();
  return y + "-" + (m < 10 ? "0" + m : m) + "-" + (d < 10 ? "0" + d : d);
}

// Helper: indica si la fecha dada es festivo en Colombia
function isColomboHoliday(date) {
  var dateStr = toLocalDateString(date);
  return COLOMBIA_HOLIDAYS_2026.indexOf(dateStr) !== -1;
}

// ─── DETECCIÓN DE HORARIO ─────────────────────────────────────────────────────
// Usa la hora LOCAL del dispositivo del empleado (new Date() ya es hora local).
// Así se respeta la zona horaria donde se encuentre el usuario.
function isOutsideWorkingHours() {
  var now        = new Date();
  var dayOfWeek  = now.getDay();   // 0=Domingo ... 6=Sábado
  var hour       = now.getHours();
  var minute     = now.getMinutes();

  // ¿Es festivo en Colombia?
  if (isColomboHoliday(now)) {
    return true;
  }

  // ¿Es día laborable (lunes a viernes)?
  var isWorkingDay = ADMIN_CONFIG.workingDays.indexOf(dayOfWeek) !== -1;
  if (!isWorkingDay) {
    return true;
  }

  // ¿Está dentro del rango horario? (startHour <= hora actual < endHour)
  var currentDecimal = hour + (minute / 60);
  if (currentDecimal < ADMIN_CONFIG.startHour || currentDecimal >= ADMIN_CONFIG.endHour) {
    return true;
  }

  return false;
}

// ─── FORMATO DE HORA ──────────────────────────────────────────────────────────
function pad(n) {
  return n < 10 ? "0" + n : "" + n;
}

function formatTime(date) {
  return pad(date.getHours()) + ":" + pad(date.getMinutes());
}

function getDayNameES(dayIndex) {
  var days = ["domingo", "lunes", "martes", "miércoles", "jueves", "viernes", "sábado"];
  return days[dayIndex];
}

function getDayNameEN(dayIndex) {
  var days = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
  return days[dayIndex];
}

function formatHour(hour) {
  return pad(hour) + ":00";
}

// ─── CONSTRUCCIÓN DEL MENSAJE ─────────────────────────────────────────────────
function buildMessage(isSpanish) {
  var now     = new Date();
  var timeStr = formatTime(now);
  var dayIdx  = now.getDay();

  if (isSpanish) {
    var dayName = getDayNameES(dayIdx);

    var plain =
      "AVISO LEGAL - COMUNICACION FUERA DE HORARIO LABORAL. " +
      "Se ha detectado que este mensaje esta siendo enviado el " + dayName + " a las " + timeStr + ", " +
      "fuera del horario laboral corporativo (lunes a viernes y dias no festivos, " +
      formatHour(ADMIN_CONFIG.startHour) + " - " + formatHour(ADMIN_CONFIG.endHour) + "). " +
      "De conformidad con la normativa vigente en materia de desconexion digital y las politicas internas de Tecnoquimicas, " +
      "el envio de comunicaciones fuera de jornada puede generar: " +
      "1) Reconocimiento y compensacion de disponibilidad fuera de la jornada ordinaria del destinatario. " +
      "2) Incumplimiento del derecho a la desconexion digital reconocido por la legislacion laboral aplicable. " +
      "3) Posibles reclamaciones laborales por parte del destinatario o sus representantes. " +
      "Se recomienda cancelar este envio y reprogramarlo dentro del horario habil.";

    var markdown =
      "**AVISO LEGAL \u2014 COMUNICACI\u00d3N FUERA DE HORARIO LABORAL**\n\n" +
      "Se ha detectado que este mensaje est\u00e1 siendo enviado el **" + dayName + " a las " + timeStr + "**, " +
      "fuera del horario laboral corporativo (lunes a viernes y d\u00edas no festivos, " +
      formatHour(ADMIN_CONFIG.startHour) + " \u2013 " + formatHour(ADMIN_CONFIG.endHour) + ").\n\n" +
      "De conformidad con la normativa vigente en materia de desconexi\u00f3n digital y las pol\u00edticas internas " +
      "de **Tecnoquímicas**, se informa que el env\u00edo de comunicaciones fuera de jornada puede generar las " +
      "siguientes implicaciones:\n\n" +
      "1. Reconocimiento y compensaci\u00f3n de disponibilidad fuera de la jornada ordinaria del destinatario.\n" +
      "2. Incumplimiento del derecho a la desconexi\u00f3n digital reconocido por la legislaci\u00f3n laboral aplicable.\n" +
      "3. Posibles reclamaciones laborales por parte del destinatario o sus representantes.\n\n" +
      "Se recomienda **cancelar este env\u00edo** y reprogramarlo dentro del horario h\u00e1bil. " +
      "Si opt\u00e1 por continuar, declara conocer y asumir las implicaciones indicadas.";

    return { plain: plain, markdown: markdown };

  } else {
    var dayNameEN = getDayNameEN(dayIdx);

    var plainEN =
      "LEGAL NOTICE - COMMUNICATION OUTSIDE WORKING HOURS. " +
      "This message is being sent on " + dayNameEN + " at " + timeStr + ", " +
      "outside corporate working hours (Monday to Friday and non-holiday days, " +
      formatHour(ADMIN_CONFIG.startHour) + " - " + formatHour(ADMIN_CONFIG.endHour) + "). " +
      "In accordance with applicable digital disconnection regulations and Tecnoquimicas internal policies, " +
      "sending communications outside working hours may result in: " +
      "1) Recognition and compensation of availability outside the recipient's regular working hours. " +
      "2) Violation of the right to digital disconnection recognized by applicable labor law. " +
      "3) Potential labor claims from the recipient or their representatives. " +
      "It is recommended to cancel this send and reschedule it within working hours.";

    var markdownEN =
      "**LEGAL NOTICE \u2014 COMMUNICATION OUTSIDE WORKING HOURS**\n\n" +
      "This message is being sent on **" + dayNameEN + " at " + timeStr + "**, " +
      "outside corporate working hours (Monday to Friday and non-holiday days, " +
      formatHour(ADMIN_CONFIG.startHour) + " \u2013 " + formatHour(ADMIN_CONFIG.endHour) + ").\n\n" +
      "In accordance with applicable digital disconnection regulations and **Tecnoquimicas** internal policies, " +
      "sending communications outside working hours may generate the following implications:\n\n" +
      "1. Recognition and compensation of availability outside the recipient\u2019s regular working hours.\n" +
      "2. Violation of the right to digital disconnection recognized by applicable labor law.\n" +
      "3. Potential labor claims from the recipient or their representatives.\n\n" +
      "It is recommended to **cancel this send** and reschedule it within working hours. " +
      "If you choose to continue, you declare that you are aware of and accept the implications stated above.";

    return { plain: plainEN, markdown: markdownEN };
  }
}

// ─── HANDLER PRINCIPAL ────────────────────────────────────────────────────────
function onMessageSendHandler(event) {
  try {
    if (!isOutsideWorkingHours()) {
      // Dentro del horario laboral: permitir el envío sin ninguna interrupción
      event.completed({ allowEvent: true });
      return;
    }

    // Detectar idioma del cliente de Outlook
    var locale    = (Office.context.displayLanguage || "es-ES").toLowerCase();
    var isSpanish = locale.startsWith("es");

    var msg = buildMessage(isSpanish);

    // Bloqueo suave: se muestra el aviso pero el usuario puede aun así enviar
    // desde la ventana de composición después de descartar el dialog.
    event.completed({
      allowEvent:           false,
      errorMessage:         msg.plain,
      errorMessageMarkdown: msg.markdown,
      cancelLabel:          isSpanish ? "Revisar envío" : "Review send"
    });

  } catch (err) {
    // Fail open: cualquier error inesperado no debe bloquear el envío de correos
    event.completed({ allowEvent: true });
  }
}

// ─── REGISTRO DEL HANDLER ─────────────────────────────────────────────────────
// OBLIGATORIO: conecta el nombre declarado en manifest.xml con la función JS.
// Si falta esta línea y SendMode=SoftBlock, los usuarios podrían ser bloqueados.
Office.actions.associate("onMessageSendHandler", onMessageSendHandler);
