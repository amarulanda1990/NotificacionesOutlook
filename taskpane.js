/*
 * taskpane.js — Panel informativo de Horario Laboral
 * ===================================================
 * Muestra en tiempo real si el usuario está dentro o fuera del horario
 * laboral corporativo configurado en ADMIN_CONFIG (launchevent.js).
 * No permite modificar la configuración — es solo lectura para el usuario.
 */

// ─── CONFIGURACIÓN (debe coincidir con ADMIN_CONFIG en launchevent.js) ────────
var ADMIN_CONFIG = {
  startHour:   7,
  endHour:     19,
  workingDays: [1, 2, 3, 4, 5]
};

// ─── FESTIVOS COLOMBIA 2026 ───────────────────────────────────────────────────
var COLOMBIA_HOLIDAYS_2026 = [
  "2026-01-01", "2026-01-12", "2026-03-23", "2026-04-02", "2026-04-03",
  "2026-05-01", "2026-05-18", "2026-06-08", "2026-06-15", "2026-07-20",
  "2026-08-07", "2026-08-17", "2026-10-12", "2026-11-02", "2026-11-16",
  "2026-12-08", "2026-12-25"
];

function toLocalDateString(date) {
  var y = date.getFullYear();
  var m = date.getMonth() + 1;
  var d = date.getDate();
  return y + "-" + (m < 10 ? "0" + m : m) + "-" + (d < 10 ? "0" + d : d);
}

function isColomboHoliday(date) {
  return COLOMBIA_HOLIDAYS_2026.indexOf(toLocalDateString(date)) !== -1;
}

// ─── CADENAS DE TEXTO BILINGÜE ────────────────────────────────────────────────
var TEXT = {
  es: {
    headerTitle:    "Horario Laboral",
    headerSub:      "Política de desconexión digital · Tecnoquímicas",
    scheduleTitle:  "Horario corporativo",
    labelDays:      "Días laborables",
    labelHours:     "Horario",
    legalTitle:     "Aviso legal",
    legalText:      "De conformidad con la normativa de desconexión digital y las políticas de Tecnoquímicas, los correos enviados fuera del horario laboral (incluyendo festivos nacionales de Colombia) pueden generar implicaciones legales para el remitente.",
    footerText:     "Tecnoquímicas · Política de Desconexión Digital",
    inside:         "Dentro del horario laboral",
    outside:        "Fuera del horario laboral",
    insideDesc:     "No se mostrará alerta al enviar correos.",
    outsideDesc:    "Se mostrará aviso legal al intentar enviar.",
    dayNames:       ["Dom", "Lun", "Mar", "Mié", "Jue", "Vie", "Sáb"],
    statusLabel:    "Estado actual"
  },
  en: {
    headerTitle:    "Working Hours",
    headerSub:      "Digital Disconnection Policy · Tecnoquímicas",
    scheduleTitle:  "Corporate schedule",
    labelDays:      "Working days",
    labelHours:     "Hours",
    legalTitle:     "Legal notice",
    legalText:      "In accordance with digital disconnection regulations and Tecnoquimicas policies, emails sent outside working hours (including Colombian national holidays) may have legal implications for the sender.",
    footerText:     "Tecnoquimicas · Digital Disconnection Policy",
    inside:         "Within working hours",
    outside:        "Outside working hours",
    insideDesc:     "No alert will be shown when sending emails.",
    outsideDesc:    "A legal notice will appear when attempting to send.",
    dayNames:       ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"],
    statusLabel:    "Current status"
  }
};

var t = TEXT.es; // idioma activo, se actualiza en Office.onReady

// ─── HELPERS ──────────────────────────────────────────────────────────────────
function pad(n) {
  return n < 10 ? "0" + n : "" + n;
}

function isOutsideWorkingHours(now) {
  // Festivo Colombia?
  if (isColomboHoliday(now)) { return true; }
  var day     = now.getDay();
  var decimal = now.getHours() + (now.getMinutes() / 60);
  var isWorkingDay = ADMIN_CONFIG.workingDays.indexOf(day) !== -1;
  return !isWorkingDay || decimal < ADMIN_CONFIG.startHour || decimal >= ADMIN_CONFIG.endHour;
}

function formatHour(h) {
  return pad(h) + ":00";
}

function getWorkingDaysLabel() {
  return ADMIN_CONFIG.workingDays.map(function(d) { return t.dayNames[d]; }).join(", ");
}

// ─── ACTUALIZAR UI ────────────────────────────────────────────────────────────
function updateTexts() {
  document.getElementById("header-title").textContent   = t.headerTitle;
  document.getElementById("header-sub").textContent     = t.headerSub;
  document.getElementById("scheduleTitle").textContent  = t.scheduleTitle;
  document.getElementById("labelDays").textContent      = t.labelDays;
  document.getElementById("labelHours").textContent     = t.labelHours;
  document.getElementById("legalTitle").textContent     = t.legalTitle;
  document.getElementById("legalText").textContent      = t.legalText;
  document.getElementById("footerText").textContent     = t.footerText;
  document.getElementById("statusLabel").textContent    = t.statusLabel;

  document.getElementById("workingDaysDisplay").textContent =
    getWorkingDaysLabel();
  document.getElementById("workingHoursDisplay").textContent =
    formatHour(ADMIN_CONFIG.startHour) + " – " + formatHour(ADMIN_CONFIG.endHour);
}

function tick() {
  var now     = new Date();
  var timeStr = pad(now.getHours()) + ":" + pad(now.getMinutes()) + ":" + pad(now.getSeconds());
  var outside = isOutsideWorkingHours(now);

  var card    = document.getElementById("statusCard");
  var timeEl  = document.getElementById("statusTime");
  var descEl  = document.getElementById("statusDesc");

  timeEl.textContent = timeStr;

  if (outside) {
    card.className    = "status-card outside";
    document.getElementById("statusLabel").textContent = t.outside;
    descEl.textContent = t.outsideDesc;
  } else {
    card.className    = "status-card inside";
    document.getElementById("statusLabel").textContent = t.inside;
    descEl.textContent = t.insideDesc;
  }
}

// ─── INICIALIZACIÓN ───────────────────────────────────────────────────────────
Office.onReady(function(info) {
  if (info.host === Office.HostType.Outlook) {
    var locale = (Office.context.displayLanguage || "es-ES").toLowerCase();
    t = locale.startsWith("es") ? TEXT.es : TEXT.en;
  }
  updateTexts();
  tick();
  setInterval(tick, 1000);
});
