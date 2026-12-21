import React, { useState, useEffect, useMemo, useRef, useCallback } from "react";
import {
  BarChart, Bar, LineChart, Line, XAxis, YAxis, CartesianGrid, Tooltip, ResponsiveContainer
} from "recharts";
import * as XLSX from "xlsx";
import JSZip from "jszip";
import { jsPDF } from "jspdf";
import { createClient } from "@supabase/supabase-js";
import { CONTRATO_TEMPLATE_B64 } from "./contratoTemplate.js";
import {
  Home, Users, Wallet, AlertTriangle, KeyRound, Plus, X, Pencil, Trash2,
  Upload, Download, ShieldCheck, ShieldAlert, DoorOpen, DoorClosed,
  ChevronLeft, ChevronRight, Loader2, Check, RefreshCw, WifiOff, History,
  LayoutGrid, RotateCcw, FileText, Paperclip, LogOut, FileSignature, Building2, Wrench, MessageCircle
} from "lucide-react";

/* ------------------------------------------------------------------ */
/* Utilidades                                                          */
/* ------------------------------------------------------------------ */

const MESES = ["Enero","Febrero","Marzo","Abril","Mayo","Junio","Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre"];
const MESES_CORTOS = ["Ene","Feb","Mar","Abr","May","Jun","Jul","Ago","Sep","Oct","Nov","Dic"];
const GASTOS_FIJOS_KEYS = ["luz", "agua", "gas", "limpieza", "internet", "ibi", "comunidad"];
const GASTOS_FIJOS_LABELS = { luz: "Luz", agua: "Agua", gas: "Gas", limpieza: "Limpieza", internet: "Internet", ibi: "IBI", comunidad: "Comunidad de Propietarios" };
const REPARACIONES_CONCEPTOS = ["Electricidad", "Fontanería", "Albañilería", "Carpintería", "Pintura", "Electrodomésticos", "Muebles", "Ropa de Cama", "Cocina"];
const OTROS_CONCEPTOS = ["Notaría", "Registro de la Propiedad", "ITP", "Otros Impuestos"];

/* ------------------------------------------------------------------ */
/* Segunda vivienda (Sangonera la Seca) — completamente independiente   */
/* de las habitaciones: ni sus ingresos ni sus gastos se suman entre sí */
/* ------------------------------------------------------------------ */

function buildEmptySegundaVivienda() {
  return {
    datos: { nombre: "", telefono: "", correo: "", fechaInicio: "", fechaFinContrato: "" },
    meses: {}
  };
}
function emptySegundaMes() {
  return {
    renta: "", fechaPagoRenta: "",
    luzImporte: "", fechaPagoLuz: "",
    aguaImporte: "", fechaPagoAgua: "",
    ibiImporte: "", ibiFecha: "",
    reparacionesItems: []
  };
}
function segundaMesData(segunda, ym) {
  return segunda.meses?.[ym] || emptySegundaMes();
}
function segundaIngresosForMonth(segunda, ym) {
  const m = segundaMesData(segunda, ym);
  if (!m.fechaPagoRenta || !m.renta) return 0;
  return Number(m.renta) || 0;
}
function segundaGastosForMonth(segunda, ym) {
  const m = segundaMesData(segunda, ym);
  const ibi = Number(m.ibiImporte) || 0;
  const reparaciones = (m.reparacionesItems || []).reduce((s, it) => s + (Number(it.importe) || 0), 0);
  return ibi + reparaciones;
}
function segundaBeneficioForMonth(segunda, ym) {
  return segundaIngresosForMonth(segunda, ym) - segundaGastosForMonth(segunda, ym);
}
function segundaAcumuladoAnual(segunda, year, fn) {
  let total = 0;
  for (let m = 1; m <= 12; m++) total += fn(segunda, ymKey(year, m));
  return total;
}
/* Acumulado de verdad desde que existe el contrato (2024), no solo del año en curso: suma
   todos los meses que tienen datos guardados, sin importar el año al que pertenezcan. */
function segundaAcumuladoTotal(segunda, fn) {
  const meses = Object.keys(segunda.meses || {});
  let total = 0;
  for (const ym of meses) total += fn(segunda, ym);
  return total;
}

const ROOM_LABELS = ["A1", "A2", "B1", "B2", "C1", "C2", "D1", "D2", "E1", "F1", "F2", "F3"];
const TOTAL_HABITACIONES = ROOM_LABELS.length;

const INCIDENCIA_ESTADOS = [
  { value: "abierta", label: "Abierta", color: "var(--danger)" },
  { value: "en_curso", label: "En curso", color: "var(--warn)" },
  { value: "cerrada", label: "Cerrada", color: "var(--ok)" },
];
// Ubicaciones donde puede darse una incidencia: las habitaciones de siempre, más Sangonera la
// Seca (la segunda vivienda), por si hay algún aviso o avería también ahí.
const INCIDENCIA_UBICACIONES = [...ROOM_LABELS, "Sangonera la Seca"];

/* Fecha real de inicio de la gestión de estos alquileres: el calendario anual de ocupación
   no marca nada como ocupado ni libre en los meses anteriores a esta fecha. */
const GESTION_INICIO = "2026-07-01";

/* Escala combinada de referencia (estatal + autonómica media aproximada) IRPF 2025/2026.
   Los tipos autonómicos reales varían según la Comunidad Autónoma: esto es solo orientativo. */
const IRPF_TRAMOS = [
  { hasta: 12450, tipo: 0.19 },
  { hasta: 20200, tipo: 0.24 },
  { hasta: 35200, tipo: 0.30 },
  { hasta: 60000, tipo: 0.37 },
  { hasta: 300000, tipo: 0.45 },
  { hasta: Infinity, tipo: 0.47 }
];
const REDUCCIONES_ALQUILER = [
  { value: 0, label: "0% — Sin reducción" },
  { value: 0.5, label: "50% — Reducción general (vivienda habitual del inquilino)" },
  { value: 0.6, label: "60% — Rehabilitación reciente de la vivienda" },
  { value: 0.7, label: "70% — Inquilino de 18–35 años o entidad social, en zona tensionada" },
  { value: 0.9, label: "90% — Zona tensionada con rebaja de renta ≥5%" }
];

function calcIrpfProgresivo(base) {
  if (base <= 0) return 0;
  let cuota = 0;
  let anterior = 0;
  for (const tramo of IRPF_TRAMOS) {
    if (base > tramo.hasta) {
      cuota += (tramo.hasta - anterior) * tramo.tipo;
      anterior = tramo.hasta;
    } else {
      cuota += (base - anterior) * tramo.tipo;
      break;
    }
  }
  return cuota;
}

function pad2(n) { return String(n).padStart(2, "0"); }
function ymKey(y, m) { return `${y}-${pad2(m)}`; }
function todayDate() { return new Date(); }
function todayISO() {
  const d = new Date();
  return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
}
function toDate(iso) { return iso ? new Date(iso + "T00:00:00") : null; }

/* La renta puede cambiar con el tiempo. En vez de un único valor fijo, cada inquilino guarda un
   historial (`historialRenta`): una lista de { desde: "YYYY-MM", importe }. Esta función devuelve
   cuál era la renta vigente en un mes concreto, buscando la entrada más reciente que ya hubiera
   entrado en vigor para ese mes — así, cambiar la renta en agosto no reescribe julio ni meses
   anteriores, que conservan la que tenían entonces. */
function rentaEnMes(t, ym) {
  const historial = Array.isArray(t.historialRenta) ? t.historialRenta : [];
  if (historial.length === 0) return Number(t.renta) || 0;

  let vigente = null;
  for (const entrada of historial) {
    if (entrada.desde <= ym && (!vigente || entrada.desde > vigente.desde)) vigente = entrada;
  }
  if (vigente) return Number(vigente.importe) || 0;

  // El mes consultado es anterior a cualquier entrada del historial (por ejemplo, si la
  // primera entrada guardada no cubre desde el inicio real del contrato). En ese caso usamos
  // la entrada más ANTIGUA que tengamos como mejor referencia — nunca la más reciente, que es
  // justo la que causaría el mismo fallo que estamos evitando.
  const masAntigua = historial.reduce((min, e) => (!min || e.desde < min.desde ? e : min), null);
  return Number(masAntigua.importe) || 0;
}
function fmtMoney(n) {
  const v = Number(n) || 0;
  return v.toLocaleString("es-ES", { style: "currency", currency: "EUR", maximumFractionDigits: 0 });
}
function fmtDate(iso) {
  if (!iso) return "—";
  const d = toDate(iso);
  if (!d || isNaN(d.getTime())) return "—";
  return d.toLocaleDateString("es-ES", { day: "2-digit", month: "2-digit", year: "numeric" });
}
function effectiveEnd(t) {
  return (t.renovado && t.nuevaFechaFin) ? t.nuevaFechaFin : t.fechaFin;
}
/* Último día en que la habitación estuvo REALMENTE ocupada por este inquilino. Si se liberó la
   habitación (activo = false) y tiene fecha de salida, manda la salida cuando es anterior al
   fin de contrato — así el calendario y la ocupación dejan de contar los meses posteriores. */
function occupancyEnd(t) {
  const fin = effectiveEnd(t);
  if (t.activo === false && t.fechaSalida) {
    return (!fin || t.fechaSalida < fin) ? t.fechaSalida : fin;
  }
  return fin;
}
function overlapsMonth(t, ym) {
  const [y, m] = ym.split("-").map(Number);
  const monthStart = new Date(y, m - 1, 1);
  const monthEnd = new Date(y, m, 0);
  const start = toDate(t.fechaInicio);
  const end = toDate(occupancyEnd(t));
  if (start && start > monthEnd) return false;
  if (end && end < monthStart) return false;
  return true;
}
function uid() { return Math.random().toString(36).slice(2, 10) + Date.now().toString(36); }

/* WhatsApp (solo inquilinos de Calle Azorín). Sin API: se abre WhatsApp con el mensaje ya
   escrito mediante enlaces wa.me y la propietaria pulsa "Enviar" en cada conversación.
   Teléfonos españoles: se aceptan con o sin +34 / 0034 y con espacios o guiones. */
function telefonoWhatsApp(tel) {
  if (!tel) return null;
  let t = String(tel).replace(/\D/g, "");
  if (t.startsWith("0034")) t = t.slice(4);
  else if (t.startsWith("34") && t.length === 11) t = t.slice(2);
  return /^[67]\d{8}$/.test(t) ? "34" + t : null;
}
function enlaceWhatsApp(tel, mensaje) {
  const num = telefonoWhatsApp(tel);
  return num ? `https://wa.me/${num}?text=${encodeURIComponent(mensaje)}` : null;
}
const PLANTILLAS_WHATSAPP = [
  { id: "pago", titulo: "Recordatorio de pago", texto: "Hola {nombre}, te recuerdo que el día {dia} toca pagar el alquiler de {mes}: {importe}. Gracias." },
  { id: "visita", titulo: "Aviso de visita", texto: "Hola {nombre}, te aviso de que el día {dia} pasaré por la vivienda. Gracias." },
  { id: "libre", titulo: "Mensaje libre", texto: "Hola {nombre}, " }
];
/* Sustituye {nombre}, {importe}, {mes} y {dia}. Devuelve el texto y las variables vacías. */
function rellenarMensajeWhatsApp(plantilla, t, ym, dia) {
  const [y, m] = ym.split("-").map(Number);
  const valores = {
    nombre: String(t.nombre || "").trim().split(" ")[0],
    importe: rentaEnMes(t, ym) ? fmtMoney(rentaEnMes(t, ym)) : "",
    mes: MESES[m - 1] ? MESES[m - 1].toLowerCase() : "",
    dia: dia ? String(dia) : ""
  };
  const faltan = [];
  const texto = plantilla.replace(/\{(nombre|importe|mes|dia)\}/g, (_, v) => {
    if (!valores[v]) { faltan.push(v); return ""; }
    return valores[v];
  });
  return { texto, faltan };
}
function daysInMonth(y, m) { return new Date(y, m, 0).getDate(); } // m: 1-12

/* Día "absoluto" (número entero de días) de una fecha ISO "YYYY-MM-DD". Se calcula en UTC para
   que el cambio de hora (último domingo de marzo y de octubre) no reste ni sume horas: antes, al
   restar fechas locales, marzo salía con 30 días ocupados de 31 y se pintaba una franja verde. */
function dayNum(iso) {
  if (!iso) return null;
  const [y, m, d] = String(iso).slice(0, 10).split("-").map(Number);
  if (!y || !m || !d) return null;
  return Math.round(Date.UTC(y, m - 1, d) / 86400000);
}

/* Ocupación de una habitación en un mes concreto del año (para el calendario anual).
   Se marca día a día qué días del mes está ocupada la habitación, así:
   - dos fichas que se solapan (p. ej. una salida y una entrada el mismo mes) no cuentan doble,
   - una habitación liberada deja de contar desde el día siguiente a su salida,
   - la barra se dibuja en su sitio: si alguien entra el día 5, los días 1-4 salen en verde
     al principio, no al final. Devuelve también los tramos (segments) en % para dibujarlos. */
function roomMonthOccupancy(tenants, roomLabel, year, month) {
  const dim = daysInMonth(year, month);
  const monthStart = dayNum(`${year}-${pad2(month)}-01`);
  const monthEnd = monthStart + dim - 1;

  const gestionInicio = dayNum(GESTION_INICIO);
  if (gestionInicio !== null && monthEnd < gestionInicio) {
    return { percent: null, segments: [], tooltip: `Antes del inicio de la gestión (${fmtDate(GESTION_INICIO)})` };
  }

  const ocupado = new Array(dim).fill(false);
  const notes = [];

  tenants
    .filter(t => matchesRoom(t.habitacion, roomLabel))
    .forEach(t => {
      const start = dayNum(t.fechaInicio);
      const endISO = occupancyEnd(t);
      const end = dayNum(endISO);
      if (start === null) return;
      if (start > monthEnd) return;
      if (end !== null && end < monthStart) return;
      if (end !== null && end < start) return; // salida anterior a la entrada: no llegó a ocuparla

      const desde = Math.max(start, monthStart);
      const hasta = end === null ? monthEnd : Math.min(end, monthEnd);
      for (let d = desde; d <= hasta; d++) ocupado[d - monthStart] = true;

      const nombre = `${t.nombre || ""} ${t.apellidos || ""}`.trim() || "Inquilino";
      if (start > monthStart) {
        notes.push(`Inicio de contrato: ${fmtDate(t.fechaInicio)} (${nombre})`);
      }
      if (end !== null && end < monthEnd) {
        const esSalida = endISO !== effectiveEnd(t);
        notes.push(`${esSalida ? "Salida (habitación liberada)" : "Fin de contrato"}: ${fmtDate(endISO)} (${nombre})`);
      }
    });

  const totalDays = ocupado.filter(Boolean).length;
  const percent = Math.round((totalDays / dim) * 100);

  // Tramos consecutivos de días ocupados / libres, en % del mes y en orden
  const segments = [];
  for (let i = 0; i < dim; i++) {
    const last = segments[segments.length - 1];
    if (last && last.ocupado === ocupado[i]) last.days++;
    else segments.push({ ocupado: ocupado[i], days: 1 });
  }
  segments.forEach(sg => { sg.width = (sg.days / dim) * 100; });

  const resumen = totalDays === dim ? "Ocupada todo el mes"
    : totalDays === 0 ? "Libre todo el mes"
    : `Ocupada ${totalDays} de ${dim} días`;
  const tooltip = [resumen, ...notes].join(" · ");
  return { percent, segments, tooltip };
}

/* ------------------------------------------------------------------ */
/* Generación de contrato de alquiler (Word)                            */
/* ------------------------------------------------------------------ */

const MESES_FIRMA = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto", "septiembre", "octubre", "noviembre", "diciembre"];

function addDaysISO(iso, days) {
  const d = toDate(iso);
  if (!d) return "";
  d.setDate(d.getDate() + days);
  return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
}

function fechaFirmaPartes(iso) {
  const d = toDate(iso);
  if (!d) return { dia: "", mes: "", anio: "" };
  return { dia: String(d.getDate()), mes: MESES_FIRMA[d.getMonth()], anio: String(d.getFullYear()) };
}

/* Convierte un número entero (0-999.999) a su forma en letras, en mayúsculas, para uso legal/contractual */
const UNIDADES = ["", "UNO", "DOS", "TRES", "CUATRO", "CINCO", "SEIS", "SIETE", "OCHO", "NUEVE", "DIEZ", "ONCE", "DOCE", "TRECE", "CATORCE", "QUINCE", "DIECISÉIS", "DIECISIETE", "DIECIOCHO", "DIECINUEVE", "VEINTE"];
const DECENAS = ["", "", "VEINTI", "TREINTA", "CUARENTA", "CINCUENTA", "SESENTA", "SETENTA", "OCHENTA", "NOVENTA"];
const CENTENAS = ["", "CIENTO", "DOSCIENTOS", "TRESCIENTOS", "CUATROCIENTOS", "QUINIENTOS", "SEISCIENTOS", "SETECIENTOS", "OCHOCIENTOS", "NOVECIENTOS"];

function numeroALetras(n) {
  n = Math.floor(Math.abs(Number(n) || 0));
  if (n === 0) return "CERO";
  if (n === 100) return "CIEN";

  function tresDigitos(num) {
    if (num === 0) return "";
    if (num === 100) return "CIEN";
    let partes = [];
    const c = Math.floor(num / 100);
    const resto = num % 100;
    if (c > 0) partes.push(CENTENAS[c]);
    if (resto > 0) {
      if (resto <= 20) {
        partes.push(UNIDADES[resto]);
      } else {
        const d = Math.floor(resto / 10);
        const u = resto % 10;
        if (d === 2) {
          partes.push(u > 0 ? `VEINTI${UNIDADES[u].toLowerCase() === "uno" ? "ÚN" : UNIDADES[u]}` : "VEINTE");
        } else {
          partes.push(u > 0 ? `${DECENAS[d]} Y ${UNIDADES[u]}` : DECENAS[d]);
        }
      }
    }
    return partes.join(" ");
  }

  if (n < 1000) return tresDigitos(n);

  if (n < 1000000) {
    const miles = Math.floor(n / 1000);
    const resto = n % 1000;
    const milesTxt = miles === 1 ? "MIL" : `${tresDigitos(miles)} MIL`;
    return resto > 0 ? `${milesTxt} ${tresDigitos(resto)}` : milesTxt;
  }
  return String(n); // fuera de rango razonable para una renta/fianza
}

/* "1.234,50" -> letras + céntimos, ej: "MIL DOSCIENTOS TREINTA Y CUATRO EUROS CON CINCUENTA CÉNTIMOS" */
function importeALetras(valor) {
  const num = Number(valor) || 0;
  const enteros = Math.floor(num);
  const centimos = Math.round((num - enteros) * 100);
  let texto = `${numeroALetras(enteros)} EUROS`;
  if (centimos > 0) {
    texto += ` CON ${numeroALetras(centimos)} CÉNTIMOS`;
  }
  return texto;
}

function base64ToUint8Array(base64) {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  return bytes;
}

function escaparXml(texto) {
  return String(texto)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;");
}

function validarContrato(tenant) {
  const obligatorios = [];
  if (!tenant.nombre?.trim()) obligatorios.push("nombre");
  if (!tenant.apellidos?.trim()) obligatorios.push("apellidos");
  if (!tenant.numeroDocumento?.trim()) obligatorios.push("documento de identidad (DNI/NIE/Pasaporte)");
  if (!tenant.habitacion?.trim()) obligatorios.push("habitación");
  if (!tenant.fechaInicio) obligatorios.push("fecha de inicio de contrato");
  if (!tenant.fechaFin) obligatorios.push("fecha de fin de contrato");
  if (!tenant.renta) obligatorios.push("renta mensual");
  if (!tenant.fianzaImporte) obligatorios.push("importe de la fianza");

  // Datos de contacto del inquilino: importantes, pero no bloquean la generación — se puede
  // avisar y dejar que decidas generar igualmente, dejando un hueco en blanco.
  const opcionales = [];
  if (!tenant.nacionalidad?.trim()) opcionales.push("nacionalidad");
  if (!tenant.telefono?.trim()) opcionales.push("teléfono");
  if (!tenant.correo?.trim()) opcionales.push("correo electrónico");

  return { obligatorios, opcionales };
}

const HUECO_EN_BLANCO = "______________________";
function valorOHueco(v) {
  return v?.trim() ? v.trim() : HUECO_EN_BLANCO;
}

/* El número que sigue a la letra del código de habitación indica cuántas camas tiene esa
   habitación en total (A1 y A2 son las dos camas de la habitación "A", por ejemplo). Contamos
   cuántos códigos de habitación distintos comparten la misma letra, entre todos los inquilinos
   que ha habido alguna vez — así una cama vacía en este momento sigue contando. */
function letraDeHabitacion(codigo) {
  const m = String(codigo || "").trim().match(/^([A-Za-z]+)/);
  return m ? m[1].toUpperCase() : "";
}
function calcularCamasHabitacion(tenants, habitacionActual) {
  const letra = letraDeHabitacion(habitacionActual);
  if (!letra) return 1;
  const codigosUnicos = new Set(
    (tenants || [])
      .map(t => String(t.habitacion || "").trim())
      .filter(cod => letraDeHabitacion(cod) === letra && cod)
  );
  codigosUnicos.add(String(habitacionActual || "").trim());
  return codigosUnicos.size;
}

/* La vivienda de Calle Azorín 6 está registrada catastralmente como dos puertas (bajo
   derecha y bajo izquierda), aunque para el negocio es una única unidad — así que las dos
   referencias van siempre juntas en todos los contratos, sin distinguir qué habitación
   corresponde a cada una. */
const REFERENCIAS_CATASTRALES = "7446704XH5074F0037XH y 7446704XH5074F0038MJ";

async function generarContratoDocx(tenant, numCamas) {
  const { obligatorios } = validarContrato(tenant);
  if (obligatorios.length) {
    throw new Error(`Faltan datos en la ficha para generar el contrato: ${obligatorios.join(", ")}.`);
  }

  const fechaFirmaISO = addDaysISO(tenant.fechaInicio, -3);
  const { dia, mes, anio } = fechaFirmaPartes(fechaFirmaISO);
  const renta = Number(tenant.renta) || 0;
  const fianza = Number(tenant.fianzaImporte) || 0;
  const meses = renta > 0 ? (Math.round((fianza / renta) * 10) / 10).toString().replace(".", ",") : "";

  const valores = {
    "@@NOMBRE_COMPLETO@@": `${tenant.nombre.trim()} ${tenant.apellidos.trim()}`,
    "@@NACIONALIDAD@@": valorOHueco(tenant.nacionalidad),
    "@@DOCUMENTO_NUM@@": tenant.numeroDocumento.trim(),
    "@@TELEFONO@@": valorOHueco(tenant.telefono),
    "@@CORREO@@": valorOHueco(tenant.correo),
    "@@HABITACION@@": tenant.habitacion.trim(),
    "@@FECHA_INICIO@@": fmtDate(tenant.fechaInicio),
    "@@FECHA_FIN@@": fmtDate(tenant.fechaFin),
    "@@RENTA_LETRAS@@": importeALetras(renta),
    "@@RENTA_CIFRA@@": renta.toLocaleString("es-ES", { minimumFractionDigits: 2, maximumFractionDigits: 2 }),
    "@@FIANZA_LETRAS@@": importeALetras(fianza),
    "@@FIANZA_CIFRA@@": fianza.toLocaleString("es-ES", { minimumFractionDigits: 2, maximumFractionDigits: 2 }),
    "@@FIANZA_MESES@@": meses,
    "@@LUGAR_FIRMA@@": "Alcantarilla",
    "@@FECHA_FIRMA_DIA@@": dia,
    "@@FECHA_FIRMA_MES@@": mes,
    "@@FECHA_FIRMA_ANIO@@": anio,
    "@@REF_CATASTRAL@@": REFERENCIAS_CATASTRALES,
    "@@NUM_CAMAS@@": String(numCamas || 1),
    "@@NUM_COMPANEROS@@": String(Math.max((numCamas || 1) - 1, 0)),
  };

  const zip = await JSZip.loadAsync(base64ToUint8Array(CONTRATO_TEMPLATE_B64));
  let xml = await zip.file("word/document.xml").async("text");
  if ((numCamas || 1) > 1) {
    // Habitación compartida: se queda la cláusula, solo se quitan los comentarios marcadores.
    xml = xml.replace("<!--CLAUSULA_COMPARTIDA_INICIO-->", "").replace("<!--CLAUSULA_COMPARTIDA_FIN-->", "");
  } else {
    // Habitación individual: se quita el párrafo entero de la cláusula, marcadores incluidos.
    xml = xml.replace(/<!--CLAUSULA_COMPARTIDA_INICIO-->[\s\S]*?<!--CLAUSULA_COMPARTIDA_FIN-->/, "");
  }
  for (const [token, valor] of Object.entries(valores)) {
    xml = xml.split(token).join(escaparXml(valor));
  }
  zip.file("word/document.xml", xml);

  const blob = await zip.generateAsync({
    type: "blob",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
  });

  const nombreArchivo = `Contrato_Hab_${tenant.habitacion}_${tenant.apellidos}`.replace(/[^a-zA-Z0-9_]/g, "_") + ".docx";
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = nombreArchivo;
  document.body.appendChild(a);
  a.click();
  document.body.removeChild(a);
  URL.revokeObjectURL(url);
}

/* Recibo de alquiler en PDF — documento simple, no es una factura (un particular no está
   obligado a facturar con IVA por alquilar su vivienda), pero sirve como comprobante de pago
   para el inquilino. La numeración correlativa (si aplica) se calcula fuera de esta función y
   se le pasa ya decidida. */
function generarReciboPDF(tenant, arrendador, etiquetaVivienda, ym, numeroRecibo) {
  const [anio, mesNum] = ym.split("-").map(Number);
  const nombreMes = MESES[mesNum - 1];
  const importe = Number(rentaEnMes(tenant, ym)) || 0;
  const hoy = new Date();
  const fechaEmision = `${String(hoy.getDate()).padStart(2, "0")}/${String(hoy.getMonth() + 1).padStart(2, "0")}/${hoy.getFullYear()}`;

  const doc = new jsPDF({ unit: "mm", format: "a4" });
  const azul = [79, 70, 229];
  const gris = [91, 97, 120];
  const negro = [15, 20, 36];
  const margen = 20;
  let y = 20;

  const logoW = 42, logoH = logoW * (124 / 320);
  doc.addImage(LOGO_APAISADO_B64, "PNG", margen, y, logoW, logoH);
  y += logoH + 14;

  doc.setDrawColor(226, 228, 242);
  doc.line(margen, y, 210 - margen, y);
  y += 10;

  doc.setFont("helvetica", "bold");
  doc.setFontSize(16);
  doc.setTextColor(...negro);
  doc.text("RECIBO DE ALQUILER", margen, y);
  if (typeof numeroRecibo === "number") {
    doc.setFontSize(11);
    doc.setTextColor(...azul);
    doc.text(`Nº ${String(numeroRecibo).padStart(3, "0")}/${anio}`, 210 - margen, y, { align: "right" });
  }
  y += 7;
  doc.setFont("helvetica", "normal");
  doc.setFontSize(9.5);
  doc.setTextColor(...gris);
  doc.text(`Fecha de emisión: ${fechaEmision}`, margen, y);
  y += 14;

  function fila(etiqueta, valor) {
    doc.setFont("helvetica", "bold");
    doc.setFontSize(9);
    doc.setTextColor(...gris);
    doc.text(etiqueta.toUpperCase(), margen, y);
    y += 5.5;
    doc.setFont("helvetica", "normal");
    doc.setFontSize(11);
    doc.setTextColor(...negro);
    doc.text(String(valor || "—"), margen, y);
    y += 10;
  }

  fila("Recibí de", `${tenant.nombre || ""} ${tenant.apellidos || ""}`.trim());
  fila("Con documento", `${tenant.tipoDocumento || "DNI"} ${tenant.numeroDocumento || ""}`.trim());
  fila("En concepto de", `Alquiler correspondiente al mes de ${nombreMes} de ${anio}`);
  fila("Vivienda / habitación", etiquetaVivienda || "—");

  doc.setFillColor(245, 246, 251);
  doc.roundedRect(margen, y, 210 - margen * 2, 18, 2, 2, "F");
  doc.setFont("helvetica", "bold");
  doc.setFontSize(9);
  doc.setTextColor(...gris);
  doc.text("IMPORTE", margen + 6, y + 7);
  doc.setFontSize(15);
  doc.setTextColor(...azul);
  doc.text(`${importe.toFixed(2).replace(".", ",")} €`, margen + 6, y + 14);
  y += 28;

  doc.setDrawColor(226, 228, 242);
  doc.line(margen, y, 210 - margen, y);
  y += 10;

  fila("Propietario/a", arrendador.nombre || "—");
  fila("NIF / DNI", arrendador.documento || "—");
  fila("Domicilio", arrendador.domicilio || "—");

  // Sello de certificación — es lo que da validez al recibo. Un recibo sin este bloque no ha
  // sido emitido a través de Susalquia por el propietario, y no debe considerarse válido.
  y += 2;
  const textoCert = `Este recibo ha sido generado y emitido por ${arrendador.nombre || "el propietario/a"} a través de Susalquia (susalquia.com), plataforma de gestión de alquileres. Un recibo de alquiler que no incluya esta certificación no ha sido emitido por esta vía y no debe considerarse válido.`;
  const lineasCert = doc.splitTextToSize(textoCert, 210 - margen * 2 - 12);
  const altoCert = 12 + lineasCert.length * 4.2;
  doc.setDrawColor(...azul);
  doc.setLineWidth(0.5);
  doc.setFillColor(238, 240, 255);
  doc.roundedRect(margen, y, 210 - margen * 2, altoCert, 2, 2, "FD");
  doc.setFont("helvetica", "bold");
  doc.setFontSize(8.5);
  doc.setTextColor(...azul);
  doc.setFillColor(...azul);
  doc.circle(margen + 8, y + 5.3, 1.6, "F");
  doc.setDrawColor(255, 255, 255);
  doc.setLineWidth(0.5);
  doc.line(margen + 7.1, y + 5.3, margen + 7.7, y + 6);
  doc.line(margen + 7.7, y + 6, margen + 9, y + 4.5);
  doc.text("RECIBO CERTIFICADO POR SUSALQUIA", margen + 12, y + 7);
  doc.setFont("helvetica", "normal");
  doc.setFontSize(8);
  doc.setTextColor(...negro);
  doc.text(lineasCert, margen + 6, y + 12.5);
  y += altoCert + 10;

  doc.setFont("helvetica", "italic");
  doc.setFontSize(8.5);
  doc.setTextColor(...gris);
  doc.text("Este recibo no constituye factura y no está sujeto a IVA.", margen, y);
  doc.text("Generado con Susalquia — susalquia.com", margen, y + 5);

  const nombreArchivo = `recibo_${(tenant.nombre || "inquilino").replace(/\s+/g, "_")}_${ym}.pdf`;
  doc.save(nombreArchivo);
}

function matchesRoom(habitacion, roomLabel) {
  const h = String(habitacion || "").trim().toUpperCase();
  if (!h) return false;
  return h === String(roomLabel).trim().toUpperCase();
}

/* La ficha de cada habitación muestra el PRIMER inquilino activo que encuentra con esa
   etiqueta. Cualquier otro inquilino activo con la misma etiqueta (o con una etiqueta que ya
   no existe) es una ficha antigua que se quedó activa por error, p. ej. tras renombrar
   habitaciones. Esta función devuelve esas fichas sobrantes. */
function fichasActivasSobrantes(tenants) {
  const elegidos = new Set();
  for (const label of ROOM_LABELS) {
    const t = tenants.find(x => x.activo && matchesRoom(x.habitacion, label));
    if (t) elegidos.add(t.id);
  }
  return tenants.filter(t => t.activo && !elegidos.has(t.id));
}

/* Conexión a Supabase (base de datos en la nube, compartida entre dispositivos) */
const SUPABASE_URL = import.meta.env.VITE_SUPABASE_URL;
const SUPABASE_ANON_KEY = import.meta.env.VITE_SUPABASE_ANON_KEY;
const SUPABASE_CONFIGURED = !!(SUPABASE_URL && SUPABASE_ANON_KEY);
const supabase = SUPABASE_CONFIGURED ? createClient(SUPABASE_URL, SUPABASE_ANON_KEY) : null;
const ROW_ID = "main"; // fila única donde vive todo el estado de la app

/* Documentos (contratos, DNI/NIE/Pasaporte, facturas) en Supabase Storage */
const DOCS_BUCKET = "documentos";

const LOGO_APAISADO_B64 = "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";

/* Datos de la propietaria para los recibos — igual que "Alcantarilla" en el contrato, van
   escritos directamente aquí porque esta app no tiene una pantalla de "Mi cuenta" donde
   guardarlos. Si cambian, se edita directamente esta constante. */
const DATOS_ARRENDADOR_RECIBO = {
  nombre: "Susana Puche Ruiz",
  documento: "52827604P",
  domicilio: "Calle Parque 14, 30833, Sangonera la Verde - Murcia",
};

function sanitizeFileName(name) {
  return String(name || "archivo").replace(/[^a-zA-Z0-9._-]/g, "_");
}

async function uploadDoc(path, file) {
  if (!supabase) throw new Error("Supabase no configurado");
  const { error } = await supabase.storage.from(DOCS_BUCKET).upload(path, file, { upsert: true });
  if (error) throw error;
  return { path, name: file.name, size: file.size, uploadedAt: new Date().toISOString() };
}

async function getDocSignedUrl(path) {
  if (!supabase) throw new Error("Supabase no configurado");
  const { data, error } = await supabase.storage.from(DOCS_BUCKET).createSignedUrl(path, 3600);
  if (error) throw error;
  return data.signedUrl;
}

async function deleteDoc(path) {
  if (!supabase) throw new Error("Supabase no configurado");
  const { error } = await supabase.storage.from(DOCS_BUCKET).remove([path]);
  if (error) throw error;
}

function emptyTenant() {
  return {
    id: uid(),
    habitacion: "",
    nombre: "",
    apellidos: "",
    tipoDocumento: "DNI",
    numeroDocumento: "",
    nacionalidad: "",
    telefono: "",
    correo: "",
    fechaInicio: todayISO(),
    fechaFin: "",
    renovado: false,
    nuevaFechaFin: "",
    empadronado: false,
    renta: 0,
    fianzaImporte: 0,
    fechaPagoFianza: "",
    fechaDevolucionFianza: "",
    fianzaRetenida: false,      // el inquilino se fue y renunció a la fianza: se la queda la propietaria
    fechaRetencionFianza: "",
    observaciones: "",
    activo: true,
    pagos: {},
    documentosContrato: [],
    documentosIdentidad: []
  };
}

function parseExcelDate(v) {
  if (!v && v !== 0) return "";
  if (v instanceof Date && !isNaN(v.getTime())) {
    return `${v.getFullYear()}-${pad2(v.getMonth() + 1)}-${pad2(v.getDate())}`;
  }
  const s = String(v).trim();
  if (!s) return "";
  let m = s.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{2,4})$/);
  if (m) {
    let [, d, mo, y] = m;
    if (y.length === 2) y = "20" + y;
    return `${y}-${pad2(Number(mo))}-${pad2(Number(d))}`;
  }
  m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (m) {
    const [, y, mo, d] = m;
    return `${y}-${pad2(Number(mo))}-${pad2(Number(d))}`;
  }
  return "";
}

function truthy(v) {
  return /^(s[ií]|x|1|true|yes)$/i.test(String(v || "").trim());
}

/* ------------------------------------------------------------------ */
/* Estilos (token system)                                              */
/* ------------------------------------------------------------------ */

const GlobalStyles = () => (
  <style>{`
    @import url('https://fonts.googleapis.com/css2?family=Manrope:wght@500;600;700;800&family=Inter:wght@400;500;600;700&family=IBM+Plex+Mono:wght@400;500;600&display=swap');

    .rg-root {
      --bg: #f7f6f2;
      --surface: #ffffff;
      --surface-alt: #f1efe9;
      --border: #e2dfd7;
      --text: #0f1424;
      --text-dim: #5b6275;
      --accent: #2f6fed;
      --accent-dim: #e7eefd;
      --ok: #15803d;
      --ok-dim: #e3f3e8;
      --warn: #b45309;
      --warn-dim: #fcf0dc;
      --danger: #dc2626;
      --danger-dim: #fde9e9;
      --info: #2f6fed;
      --info-dim: #e7eefd;
      --radius: 12px;
      font-family: 'Inter', sans-serif;
      background: var(--bg);
      color: var(--text);
      min-height: 100vh;
    }
    .rg-root * { box-sizing: border-box; }
    .rg-display { font-family: 'Manrope', sans-serif; }
    .rg-mono { font-family: 'IBM Plex Mono', monospace; }

    .rg-shell { display: flex; min-height: 100vh; }
    .rg-sidebar {
      width: 220px; flex-shrink: 0; background: var(--surface);
      border-right: 1px solid var(--border);
      display: flex; flex-direction: column; padding: 20px 14px;
      gap: 4px;
    }
    .rg-brand {
      display: flex; align-items: center; gap: 10px; padding: 6px 10px 22px 10px;
      color: var(--accent);
    }
    .rg-brand-stack { flex-direction: column; align-items: flex-start; }
    .rg-brand-logo { height: 34px; width: auto; display: block; }
    .rg-brand-mark {
      width: 34px; height: 34px; border-radius: 8px; background: var(--accent-dim);
      display: flex; align-items: center; justify-content: center; color: var(--accent);
      flex-shrink: 0;
    }
    .rg-nav-item {
      display: flex; align-items: center; gap: 10px;
      padding: 10px 12px; border-radius: 8px;
      color: var(--text-dim); cursor: pointer; font-size: 13.5px; font-weight: 500;
      transition: background .15s ease, color .15s ease;
      border: none; background: transparent; width: 100%; text-align: left;
    }
    .rg-nav-item:hover { background: var(--surface-alt); color: var(--text); }
    .rg-nav-item.active { background: var(--accent-dim); color: var(--accent); }
    .rg-nav-badge {
      margin-left: auto; background: var(--danger); color: #fff; font-size: 10.5px;
      font-weight: 700; border-radius: 999px; padding: 1px 7px; font-family: 'IBM Plex Mono', monospace;
    }
    .rg-sidebar-footer { margin-top: auto; padding: 10px; font-size: 11px; color: var(--text-dim); }

    .rg-main { flex: 1; padding: 28px 34px; overflow-x: hidden; max-width: 1280px; }

    .rg-topbar { display: flex; align-items: center; justify-content: space-between; margin-bottom: 22px; flex-wrap: wrap; gap: 14px; }
    .rg-h1 { font-family: 'Manrope', sans-serif; font-size: 26px; font-weight: 600; margin: 0; }
    .rg-sub { color: var(--text-dim); font-size: 13px; margin-top: 3px; }

    .rg-month-picker { display: flex; align-items: center; gap: 6px; background: var(--surface); border: 1px solid var(--border); border-radius: 10px; padding: 4px; }
    .rg-month-picker span { font-family: 'IBM Plex Mono', monospace; font-size: 13px; min-width: 118px; text-align: center; text-transform: capitalize; }
    .rg-icon-btn {
      background: transparent; border: none; color: var(--text-dim); cursor: pointer;
      width: 28px; height: 28px; display: flex; align-items: center; justify-content: center;
      border-radius: 6px; transition: background .15s ease, color .15s ease;
    }
    .rg-icon-btn:hover { background: var(--surface-alt); color: var(--accent); }

    .rg-card { background: var(--surface); border: 1px solid var(--border); border-radius: var(--radius); }
    .rg-grid-cards { display: grid; grid-template-columns: repeat(4, 1fr); gap: 14px; margin-bottom: 20px; }
    .rg-grid-cards.cols-3 { grid-template-columns: repeat(3, 1fr); }
    .rg-grid-cards.cols-5 { grid-template-columns: repeat(5, 1fr); }
    @media (max-width: 980px) { .rg-grid-cards, .rg-grid-cards.cols-3, .rg-grid-cards.cols-5 { grid-template-columns: repeat(2, 1fr); } }
    @media (max-width: 600px) { .rg-grid-cards, .rg-grid-cards.cols-3, .rg-grid-cards.cols-5 { grid-template-columns: 1fr; } }

    .rg-rooms-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(210px, 1fr)); gap: 14px; }
    .rg-room-card { background: var(--surface); border: 1px solid var(--border); border-radius: var(--radius); padding: 16px; display: flex; flex-direction: column; }
    .rg-room-card.rg-room-free { border-style: dashed; }
    .rg-room-card.rg-room-occupied { border-color: var(--ok); }
    .rg-room-number { font-family: 'Manrope', sans-serif; font-size: 17px; font-weight: 600; margin-bottom: 8px; }

    .rg-stat { padding: 16px 18px; }
    .rg-stat-label { font-size: 11px; text-transform: uppercase; letter-spacing: .06em; color: var(--text-dim); margin-bottom: 8px; }
    .rg-stat-value { font-family: 'IBM Plex Mono', monospace; font-size: 22px; font-weight: 600; }

    .rg-chart-card { padding: 18px 20px 8px 4px; margin-bottom: 18px; }
    .rg-chart-title { font-family: 'Manrope', sans-serif; font-size: 16px; font-weight: 600; padding: 0 16px; margin-bottom: 6px; }

    .rg-btn {
      font-family: 'Inter', sans-serif; background: var(--accent); color: #ffffff; border: none;
      border-radius: 8px; padding: 9px 15px; font-weight: 600; font-size: 13px; cursor: pointer;
      display: inline-flex; align-items: center; gap: 6px; transition: filter .15s ease; white-space: nowrap;
    }
    .rg-btn:hover { filter: brightness(1.12); }
    .rg-btn:focus-visible, .rg-icon-btn:focus-visible, .rg-nav-item:focus-visible { outline: 2px solid var(--accent); outline-offset: 2px; }
    .rg-btn-ghost { background: transparent; color: var(--text); border: 1px solid var(--border); }
    .rg-btn-ghost:hover { background: var(--surface-alt); filter: none; }
    .rg-btn-danger { background: var(--danger); color: #fff; }
    .rg-btn:disabled { opacity: .5; cursor: not-allowed; }

    .rg-input, .rg-select, .rg-textarea {
      background: var(--bg); border: 1px solid var(--border); color: var(--text);
      border-radius: 7px; padding: 8px 10px; font-size: 13.5px; font-family: 'Inter', sans-serif; width: 100%;
    }
    .rg-textarea { resize: vertical; min-height: 60px; font-family: 'Inter', sans-serif; }
    .rg-input:focus, .rg-select:focus, .rg-textarea:focus { outline: 2px solid var(--accent); outline-offset: 1px; }
    .rg-label { font-size: 11px; text-transform: uppercase; letter-spacing: .05em; color: var(--text-dim); margin-bottom: 5px; display: block; }
    .rg-field { margin-bottom: 14px; }
    .rg-check { display: flex; align-items: center; gap: 8px; font-size: 13px; cursor: pointer; }
    .rg-check input { width: 16px; height: 16px; accent-color: var(--accent); }

    .rg-badge { display: inline-flex; align-items: center; gap: 4px; padding: 3px 10px; border-radius: 999px; font-size: 11px; font-weight: 600; font-family: 'IBM Plex Mono', monospace; white-space: nowrap; }
    .rg-badge-ok { background: var(--ok-dim); color: var(--ok); }
    .rg-badge-danger { background: var(--danger-dim); color: var(--danger); }
    .rg-badge-warn { background: var(--warn-dim); color: var(--warn); }
    .rg-badge-info { background: var(--info-dim); color: var(--info); }
    .rg-badge-neutral { background: var(--surface-alt); color: var(--text-dim); }
    .rg-fianza-opciones { display: flex; flex-direction: column; gap: 8px; margin-top: 6px; }
    .rg-fianza-opcion {
      display: flex; gap: 10px; align-items: flex-start; padding: 10px 12px; border-radius: 10px;
      border: 1px solid var(--border); background: var(--surface); cursor: pointer; font-size: 13.5px;
      transition: border-color .15s ease, background .15s ease;
    }
    .rg-fianza-opcion:hover { border-color: var(--accent); }
    .rg-fianza-opcion.activa { border-color: var(--accent); background: var(--accent-dim); }
    .rg-fianza-opcion input { margin-top: 3px; accent-color: var(--accent); }
    .rg-fianza-opcion-sub { display: block; font-size: 12px; color: var(--text-dim); margin-top: 2px; }
    .rg-fianza-celda { display: flex; flex-direction: column; align-items: flex-start; gap: 5px; }
    .rg-btn.rg-btn-mini { font-size: 11.5px; padding: 4px 8px; white-space: nowrap; }
    .rg-link-btn { background: none; border: 0; padding: 0; font: inherit; font-size: 11.5px; color: var(--text-dim); text-decoration: underline; cursor: pointer; }
    .rg-link-btn:hover { color: var(--accent); }
    .rg-fianzas-cols { display: grid; grid-template-columns: 1fr 1fr; gap: 14px; margin-bottom: 20px; }
    @media (max-width: 980px) { .rg-fianzas-cols { grid-template-columns: 1fr; } }
    .rg-fianzas-lista { list-style: none; margin: 0; padding: 0; }
    .rg-fianzas-lista li { display: flex; align-items: center; gap: 10px; padding: 9px 0; border-bottom: 1px solid var(--border); font-size: 13px; }
    .rg-fianzas-lista li:last-child { border-bottom: 0; }
    .rg-fianzas-total { display: flex; justify-content: space-between; align-items: baseline; padding-top: 10px; margin-top: 4px; border-top: 2px solid var(--border); font-weight: 700; }

    .rg-stamp {
      border: 1.5px solid currentColor; border-radius: 6px; transform: rotate(-2deg);
      display: inline-block; padding: 2px 9px; font-family: 'IBM Plex Mono', monospace;
      font-weight: 700; font-size: 10px; letter-spacing: .08em; text-transform: uppercase; cursor: pointer;
      background: transparent;
    }

    .rg-table-wrap { overflow-x: auto; }
    .rg-table { width: 100%; border-collapse: collapse; font-size: 13.5px; }
    .rg-table th { text-align: left; color: var(--text-dim); font-weight: 600; font-size: 11px; text-transform: uppercase; letter-spacing: .04em; padding: 10px 12px; border-bottom: 1px solid var(--border); white-space: nowrap; }
    .rg-table td { padding: 11px 12px; border-bottom: 1px solid var(--border); vertical-align: middle; white-space: nowrap; }
    .rg-table tr:hover td { background: var(--surface-alt); }
    .rg-table tr:last-child td { border-bottom: none; }
    .rg-table th:last-child, .rg-table td:last-child {
      position: sticky; right: 0; background: var(--surface);
      box-shadow: -8px 0 10px -8px rgba(15,20,36,.14);
    }
    .rg-table tr:hover td:last-child { background: var(--surface-alt); }
    .rg-table tr:last-child td:last-child { border-bottom: none; }

    /* Calendario anual de ocupación (Habitaciones): fija la columna de habitación, no la última */
    .rg-occupancy-table th, .rg-occupancy-table td { padding: 6px 5px; text-align: center; }
    .rg-occupancy-table th:first-child, .rg-occupancy-table td:first-child { text-align: left; padding-left: 12px; }
    .rg-occupancy-table th:last-child, .rg-occupancy-table td:last-child {
      position: static; box-shadow: none; background: transparent;
    }
    .rg-occupancy-table tr:hover td:last-child { background: var(--surface-alt); }
    .rg-occupancy-table th:first-child, .rg-occupancy-table td:first-child {
      position: sticky; left: 0; background: var(--surface); z-index: 1;
      box-shadow: 8px 0 10px -8px rgba(15,20,36,.14);
    }
    .rg-occupancy-table tr:hover td:first-child { background: var(--surface-alt); }
    .rg-occ-track { width: 100%; min-width: 34px; height: 20px; border-radius: 5px; background: var(--border); overflow: hidden; margin: 0 auto; display: flex; }
    .rg-occ-fill { height: 100%; transition: width .2s ease; }
    .rg-occ-fill-ocupado { background: var(--danger); }
    .rg-occ-fill-libre { background: var(--ok); }
    .rg-occ-track.rg-occ-na {
      background: repeating-linear-gradient(45deg, var(--surface-alt), var(--surface-alt) 4px, var(--bg) 4px, var(--bg) 8px);
      opacity: .6;
    }

    .rg-empty { padding: 40px 20px; text-align: center; color: var(--text-dim); }
    .rg-empty svg { margin-bottom: 10px; opacity: .5; }

    .rg-modal-overlay { position: fixed; inset: 0; background: rgba(15,20,36,.45); display: flex; align-items: flex-start; justify-content: center; z-index: 60; padding: 40px 16px; overflow-y: auto; }
    .rg-modal { background: var(--surface); border: 1px solid var(--border); border-radius: 14px; max-width: 760px; width: 100%; padding: 26px; margin-bottom: 40px; }
    .rg-modal-header { display: flex; align-items: center; justify-content: space-between; margin-bottom: 18px; }
    .rg-login-card { width: 100%; max-width: 360px; padding: 28px 26px; }
    .rg-modal-title { font-family: 'Manrope', sans-serif; font-size: 20px; font-weight: 600; }
    .rg-section-title { font-size: 12px; text-transform: uppercase; letter-spacing: .06em; color: var(--accent); font-weight: 700; margin: 20px 0 10px 0; padding-top: 14px; border-top: 1px solid var(--border); }
    .rg-section-title:first-of-type { border-top: none; padding-top: 0; margin-top: 0; }
    .rg-form-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 0 14px; }
    @media (max-width: 620px) { .rg-form-grid { grid-template-columns: 1fr; } }

    .rg-pago-grid { display: grid; grid-template-columns: repeat(6, 1fr); gap: 6px; }
    @media (max-width: 620px) { .rg-pago-grid { grid-template-columns: repeat(3, 1fr); } }
    .rg-pago-cell {
      border: 1px solid var(--border); border-radius: 7px; padding: 6px 4px; text-align: center;
      cursor: pointer; font-size: 11px; user-select: none; transition: background .12s ease;
    }
    .rg-pago-cell.paid { background: var(--ok-dim); border-color: var(--ok); color: var(--ok); }
    .rg-pago-cell.unpaid { background: var(--danger-dim); border-color: var(--danger); color: var(--danger); }
    .rg-pago-cell:hover { filter: brightness(1.15); }

    .rg-doc-block { background: var(--bg); border: 1px solid var(--border); border-radius: 10px; padding: 12px 14px; margin-bottom: 12px; }
    .rg-doc-block-header { display: flex; align-items: center; justify-content: space-between; gap: 10px; font-size: 12.5px; font-weight: 600; margin-bottom: 8px; }
    @media (max-width: 620px) {
      .rg-doc-block-header { flex-direction: column; align-items: stretch; gap: 8px; }
      .rg-doc-block-header > div { display: flex; flex-direction: column; gap: 8px; width: 100%; }
      .rg-doc-block-header > div button { width: 100%; justify-content: center; }
    }
    .rg-doc-empty { font-size: 12px; color: var(--text-dim); }
    .rg-doc-list { list-style: none; margin: 0; padding: 0; display: flex; flex-direction: column; gap: 6px; }
    .rg-doc-list li { display: flex; align-items: center; gap: 8px; font-size: 12.5px; color: var(--text-dim); }
    .rg-doc-name { color: var(--text); cursor: pointer; text-decoration: underline; text-underline-offset: 2px; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; max-width: 260px; }
    .rg-doc-name:hover { color: var(--accent); }
    .rg-doc-date { margin-left: auto; font-size: 11px; color: var(--text-dim); font-family: 'IBM Plex Mono', monospace; }

    .rg-factura-row { display: flex; align-items: center; gap: 6px; margin-top: 6px; }

    .rg-date-clear-wrap { position: relative; }
    .rg-date-clear-wrap .rg-input { padding-right: 34px; }
    .rg-date-clear-wrap input[type="date"]::-webkit-clear-button { display: none; }
    .rg-date-clear-btn {
      position: absolute; right: 30px; top: 50%; transform: translateY(-50%);
      width: 20px; height: 20px; display: flex; align-items: center; justify-content: center;
      background: var(--surface-alt); color: var(--text-dim); border: none; border-radius: 50%;
      cursor: pointer; padding: 0;
    }
    .rg-date-clear-btn:hover { background: var(--danger-dim); color: var(--danger); }
    .rg-pago-status { font-size: 11px; margin-top: 5px; }
    .rg-pago-status.is-paid { color: var(--ok); }
    .rg-pago-status.is-pending { color: var(--text-dim); }

    .rg-items-block { background: var(--bg); border: 1px solid var(--border); border-radius: 10px; padding: 14px 16px; margin-bottom: 12px; }
    .rg-items-block-header { display: flex; align-items: center; justify-content: space-between; font-size: 13px; font-weight: 600; margin-bottom: 10px; }
    .rg-items-empty { font-size: 12.5px; color: var(--text-dim); margin-bottom: 8px; }
    .rg-item-row { display: flex; align-items: center; gap: 8px; margin-bottom: 8px; }
    .rg-item-row .rg-select { flex: 1 1 auto; }
    .rg-item-amount { width: 110px; flex: 0 0 110px; }
    .rg-items-actions { display: flex; align-items: center; gap: 16px; flex-wrap: wrap; margin-top: 4px; }
    .rg-chip { display: inline-flex; align-items: center; gap: 5px; background: var(--accent-dim); color: var(--accent); border: none; border-radius: 999px; padding: 4px 10px; font-size: 11px; font-weight: 600; cursor: pointer; }
    .rg-btn-link { display: inline-flex; align-items: center; gap: 5px; background: transparent; border: none; color: var(--text-dim); font-size: 11px; cursor: pointer; margin-top: 6px; padding: 0; }
    .rg-btn-link:hover { color: var(--accent); }

    .rg-toast {
      position: fixed; bottom: 22px; left: 50%; transform: translateX(-50%);
      background: var(--surface); border: 1px solid var(--accent); color: var(--text);
      padding: 11px 20px; border-radius: 10px; font-size: 13px; z-index: 100;
      display: flex; align-items: center; gap: 8px; box-shadow: 0 8px 24px rgba(15,20,36,.16);
    }

    .rg-save-indicator { display: flex; align-items: center; gap: 6px; font-size: 11.5px; color: var(--text-dim); }
    .rg-save-indicator svg { animation: rg-spin 1s linear infinite; }
    @keyframes rg-spin { from { transform: rotate(0deg); } to { transform: rotate(360deg); } }

    .rg-alert-group { margin-bottom: 20px; }
    .rg-alert-group-header { display: flex; align-items: center; gap: 8px; font-family: 'Manrope', sans-serif; font-size: 16px; font-weight: 600; margin-bottom: 10px; }
    .rg-alert-item {
      display: flex; align-items: center; justify-content: space-between; gap: 12px;
      padding: 12px 16px; border-radius: 10px; margin-bottom: 8px; cursor: pointer;
      border: 1px solid var(--border); transition: background .15s ease;
    }
    .rg-alert-item:hover { background: var(--surface-alt); }
    .rg-alert-item-name { font-weight: 600; font-size: 13.5px; }
    .rg-alert-item-sub { font-size: 12px; color: var(--text-dim); }

    .rg-confirm-box { max-width: 400px; }

    @media (max-width: 800px) {
      .rg-shell { flex-direction: column; }
      .rg-sidebar { width: 100%; flex-direction: row; align-items: center; overflow-x: auto; padding: 12px; }
      .rg-brand { padding: 0 10px 0 0; }
      .rg-sidebar-footer { display: none; }
      .rg-main { padding: 20px 20px 90px 20px; }
    }

    .rg-mobile-logout { display: none; }
    @media (max-width: 800px) {
      .rg-mobile-logout {
        display: flex; align-items: center; justify-content: center; gap: 7px;
        position: fixed; left: 16px; right: 16px; bottom: 16px; z-index: 60;
        background: var(--surface); border: 1px solid var(--border); color: var(--danger);
        padding: 13px 16px; border-radius: 12px; font-size: 13.5px; font-weight: 600;
        box-shadow: 0 10px 28px rgba(15,20,36,.18); cursor: pointer;
      }
      .rg-mobile-logout:active { background: var(--surface-alt); }
    }
    @media (prefers-reduced-motion: reduce) {
      .rg-root * { transition: none !important; animation: none !important; }
    }
  `}</style>
);

/* ------------------------------------------------------------------ */
/* App                                                                  */
/* ------------------------------------------------------------------ */

/* ------------------------------------------------------------------ */
/* Pantalla de acceso (email + contraseña)                              */
/* ------------------------------------------------------------------ */

function LoginScreen() {
  const [email, setEmail] = useState("");
  const [password, setPassword] = useState("");
  const [error, setError] = useState("");
  const [submitting, setSubmitting] = useState(false);

  async function handleSubmit(e) {
    e.preventDefault();
    if (!email.trim() || !password) {
      setError("Introduce tu correo y tu contraseña.");
      return;
    }
    setSubmitting(true);
    setError("");
    try {
      const { error: authError } = await supabase.auth.signInWithPassword({
        email: email.trim(),
        password
      });
      if (authError) {
        setError(authError.message === "Invalid login credentials"
          ? "Correo o contraseña incorrectos."
          : authError.message);
      }
      // Si el login es correcto, el listener onAuthStateChange de App
      // detecta la sesión y esta pantalla se sustituye automáticamente.
    } catch (e2) {
      console.error(e2);
      setError("No se pudo conectar. Comprueba tu conexión a internet.");
    } finally {
      setSubmitting(false);
    }
  }

  return (
    <div className="rg-root" style={{ display: "flex", alignItems: "center", justifyContent: "center", height: "100vh", padding: 20 }}>
      <GlobalStyles />
      <form className="rg-card rg-login-card" onSubmit={handleSubmit}>
        <div className="rg-brand rg-brand-stack" style={{ marginBottom: 22, padding: 0 }}>
          <img src="data:image/png;base64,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" alt="Susalquia" className="rg-brand-logo" />
          <div style={{ fontSize: 10, color: "var(--text-dim)", marginTop: 6 }}>La forma fácil de gestionar tus alquileres</div>
        </div>

        <div className="rg-field">
          <label className="rg-label">Correo electrónico</label>
          <input
            className="rg-input" type="email" autoComplete="username" value={email}
            onChange={(e) => setEmail(e.target.value)} placeholder="tucorreo@ejemplo.com" autoFocus
          />
        </div>
        <div className="rg-field">
          <label className="rg-label">Contraseña</label>
          <input
            className="rg-input" type="password" autoComplete="current-password" value={password}
            onChange={(e) => setPassword(e.target.value)} placeholder="••••••••"
          />
        </div>

        {error && (
          <div style={{ background: "var(--danger-dim)", color: "var(--danger)", borderRadius: 8, padding: "9px 12px", fontSize: 12.5, marginBottom: 14 }}>{error}</div>
        )}

        <button type="submit" className="rg-btn" style={{ width: "100%", justifyContent: "center" }} disabled={submitting}>
          {submitting ? "Entrando…" : "Iniciar sesión"}
        </button>

        <div style={{ fontSize: 11.5, color: "var(--text-dim)", marginTop: 16, textAlign: "center", lineHeight: 1.5 }}>
          El acceso se da de alta manualmente. Si no tienes usuario, contacta con quien administra esta aplicación.
        </div>
      </form>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* App                                                                  */
/* ------------------------------------------------------------------ */

export default function App() {
  const now = todayDate();
  const [tenants, setTenants] = useState([]);
  const [incidencias, setIncidencias] = useState([]);
  const [expenses, setExpenses] = useState({});
  const [view, setView] = useState("dashboard");
  const [loaded, setLoaded] = useState(false);
  const [saving, setSaving] = useState(false);
  const [selectedMonth, setSelectedMonth] = useState(ymKey(now.getFullYear(), now.getMonth() + 1));
  const [showForm, setShowForm] = useState(false);
  const [editingTenant, setEditingTenant] = useState(null);
  const [confirmDelete, setConfirmDelete] = useState(null);
  const [confirmFree, setConfirmFree] = useState(null);
  const [fechaLiberar, setFechaLiberar] = useState("");
  const [destinoFianza, setDestinoFianza] = useState("pendiente"); // al liberar: pendiente | devuelta | retenida
  const [toast, setToast] = useState(null);
  const [irpfReduccion, setIrpfReduccion] = useState(0.5);
  const [segunda, setSegunda] = useState(() => buildEmptySegundaVivienda());
  const [connError, setConnError] = useState(false);
  const [session, setSession] = useState(null);
  const [authChecked, setAuthChecked] = useState(false);
  const fileInputRef = useRef(null);
  const saveTimer = useRef(null);
  const toastTimer = useRef(null);

  const [selYear, selMonthNum] = selectedMonth.split("-").map(Number);

  function notify(msg) {
    setToast(msg);
    if (toastTimer.current) clearTimeout(toastTimer.current);
    toastTimer.current = setTimeout(() => setToast(null), 3800);
  }

  /* Comprobar sesión de usuario (login con email y contraseña) */
  useEffect(() => {
    if (!SUPABASE_CONFIGURED) { setAuthChecked(true); return; }
    supabase.auth.getSession().then(({ data }) => {
      setSession(data.session);
      setAuthChecked(true);
    });
    const { data: sub } = supabase.auth.onAuthStateChange((_event, newSession) => {
      setSession(newSession);
    });
    return () => { sub?.subscription?.unsubscribe(); };
  }, []);

  async function handleSignOut() {
    await supabase.auth.signOut();
    setLoaded(false);
    notify("Sesión cerrada.");
  }

  /* Carga inicial y recarga al volver a la pestaña (útil entre dispositivos) */
  const skipNextSaveRef = useRef(false);

  const loadFromServer = useCallback(async ({ silent } = {}) => {
    if (!SUPABASE_CONFIGURED) { setLoaded(true); return; }
    try {
      const { data, error } = await supabase
        .from("rental_app_state")
        .select("*")
        .eq("id", ROW_ID)
        .maybeSingle();
      if (error) throw error;
      if (data) {
        skipNextSaveRef.current = true;
        // Inquilinos que se liberaron antes de que existiera la fecha de salida: se les fija hoy
        // (o el fin de contrato si ya pasó) para que el calendario deje de pintarlos como ocupados.
        const hoy = todayISO();
        let migrados = false;
        const cargados = (Array.isArray(data.tenants) ? data.tenants : []).map(t => {
          if (t.activo !== false || t.fechaSalida) return t;
          migrados = true;
          const fin = effectiveEnd(t);
          return { ...t, fechaSalida: (fin && fin < hoy) ? fin : hoy };
        });
        if (migrados) skipNextSaveRef.current = false; // guardar la fecha para que no cambie cada día
        setTenants(cargados);
        setExpenses(data.expenses && typeof data.expenses === "object" ? data.expenses : {});
        if (typeof data.irpf_reduccion === "number") setIrpfReduccion(data.irpf_reduccion);
        if (data.segunda_vivienda && typeof data.segunda_vivienda === "object") {
          setSegunda({ ...buildEmptySegundaVivienda(), ...data.segunda_vivienda });
        }
        setIncidencias(Array.isArray(data.incidencias) ? data.incidencias : []);
      } else {
        await supabase.from("rental_app_state").upsert({ id: ROW_ID, tenants: [], expenses: {}, irpf_reduccion: 0.5, segunda_vivienda: buildEmptySegundaVivienda(), incidencias: [] });
      }
      setConnError(false);
    } catch (e) {
      console.error("Error al cargar de Supabase", e);
      setConnError(true);
      if (!silent) notify("No se pudo conectar con la base de datos. Revisa tu conexión.");
    } finally {
      setLoaded(true);
    }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  useEffect(() => {
    if (SUPABASE_CONFIGURED && session) loadFromServer();
  }, [session, loadFromServer]);

  useEffect(() => {
    function refresh() { if (session) loadFromServer({ silent: true }); }
    function onVisibility() { if (document.visibilityState === "visible") refresh(); }
    window.addEventListener("focus", refresh);
    document.addEventListener("visibilitychange", onVisibility);
    return () => {
      window.removeEventListener("focus", refresh);
      document.removeEventListener("visibilitychange", onVisibility);
    };
  }, [session, loadFromServer]);

  /* Guardado con debounce */
  useEffect(() => {
    if (!loaded || !SUPABASE_CONFIGURED) return;
    if (skipNextSaveRef.current) { skipNextSaveRef.current = false; return; }
    setSaving(true);
    if (saveTimer.current) clearTimeout(saveTimer.current);
    saveTimer.current = setTimeout(async () => {
      try {
        const { error } = await supabase.from("rental_app_state").upsert({
          id: ROW_ID, tenants, expenses, irpf_reduccion: irpfReduccion, segunda_vivienda: segunda, incidencias, updated_at: new Date().toISOString()
        });
        if (error) throw error;
        setConnError(false);
      } catch (e) {
        console.error("Error al guardar en Supabase", e);
        setConnError(true);
        notify("No se pudieron guardar los cambios. Comprueba tu conexión.");
      } finally {
        setSaving(false);
      }
    }, 700);
    return () => clearTimeout(saveTimer.current);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [tenants, expenses, irpfReduccion, segunda, incidencias, loaded]);

  /* --------------------------- Cálculos --------------------------- */

  function incomeForMonth(ym) {
    return tenants.reduce((sum, t) => sum + (t.pagos && t.pagos[ym] ? rentaEnMes(t, ym) : 0), 0);
  }
  /* Habitaciones ocupadas en un mes, contadas POR HABITACIÓN y en proporción a los días
     (igual que el calendario de Habitaciones). Antes se contaban inquilinos que tocaban el mes,
     así que los que se habían ido o las fichas duplicadas inflaban la ocupación hasta el 100%. */
  function occupancyForMonth(ym) {
    const [y, m] = ym.split("-").map(Number);
    const total = ROOM_LABELS.reduce((s, label) => {
      const { percent } = roomMonthOccupancy(tenants, label, y, m);
      return s + (percent || 0) / 100;
    }, 0);
    return Math.round(total * 10) / 10;
  }
  function occupancyPctForMonth(ym) {
    return (occupancyForMonth(ym) / TOTAL_HABITACIONES) * 100;
  }
  function incomeEmpadronadosForMonth(ym) {
    return tenants.reduce((sum, t) => sum + (t.empadronado && t.pagos && t.pagos[ym] ? rentaEnMes(t, ym) : 0), 0);
  }
  function incomeEmpadronadosForYear(year) {
    let total = 0;
    for (let m = 1; m <= 12; m++) total += incomeEmpadronadosForMonth(ymKey(year, m));
    return total;
  }
  function fixedExpensesForMonth(ym) {
    const e = expenses[ym] || {};
    const simple = GASTOS_FIJOS_KEYS.reduce((s, k) => s + (Number(e[k]) || 0), 0);
    const reparaciones = (e.reparacionesItems || []).reduce((s, it) => s + (Number(it.importe) || 0), 0);
    const otros = (e.otrosItems || []).reduce((s, it) => s + (Number(it.importe) || 0), 0);
    return simple + reparaciones + otros;
  }
  function getGestionConfig() {
    return expenses._settings || { modo: "porcentaje", porcentaje: 15, fijo: 0 };
  }
  function managementFeeForMonth(ym) {
    const cfg = getGestionConfig();
    if (cfg.modo === "fijo") return Number(cfg.fijo) || 0;
    return incomeForMonth(ym) * ((Number(cfg.porcentaje) || 0) / 100);
  }
  function updateGestionConfig(patch) {
    setExpenses(prev => ({
      ...prev,
      _settings: { ...(prev._settings || { modo: "porcentaje", porcentaje: 15, fijo: 0 }), ...patch }
    }));
  }
  /* La numeración correlativa empieza en 2027 — antes de esa fecha, los recibos no llevan
     número. Pero en los dos casos, hace falta generar el recibo al menos una vez para que el
     inquilino pueda verlo en su Portal — así queda claro que un recibo solo existe porque tú lo
     has emitido, evitando cualquier disputa sobre si un pago está confirmado o no. Cada
     inquilino guarda, dentro de su propia ficha, qué recibos ya se han emitido (con su número,
     si le corresponde) — y la cuenta de "cuál es el siguiente número" se guarda a nivel de
     cuenta, por año. Esto se actualiza aquí mismo, directamente sobre los datos guardados — no
     depende de pulsar "Guardar" en la ficha. */
  const ANIO_INICIO_NUMERACION_RECIBOS = 2027;
  function obtenerOAsignarNumeroRecibo(tenantId, ym) {
    const anio = ym.slice(0, 4);
    const requiereNumero = Number(anio) >= ANIO_INICIO_NUMERACION_RECIBOS;

    const tenantActual = tenants.find(t => t.id === tenantId);
    if (tenantActual?.recibos?.[ym]) return tenantActual.recibos[ym];

    let valorAsignado = true;
    if (requiereNumero) {
      const contadores = expenses._settings?.contadoresRecibos || {};
      const siguiente = (contadores[anio] || 0) + 1;
      updateGestionConfig({ contadoresRecibos: { ...contadores, [anio]: siguiente } });
      valorAsignado = siguiente;
    }

    setTenants(prev => prev.map(t => (t.id === tenantId ? { ...t, recibos: { ...(t.recibos || {}), [ym]: valorAsignado } } : t)));
    return valorAsignado;
  }
  function totalExpensesForMonth(ym) {
    return fixedExpensesForMonth(ym) + managementFeeForMonth(ym);
  }
  function netProfitForMonth(ym) {
    return incomeForMonth(ym) - totalExpensesForMonth(ym);
  }
  function profitabilityForMonth(ym) {
    const inc = incomeForMonth(ym);
    if (inc <= 0) return 0;
    return (netProfitForMonth(ym) / inc) * 100;
  }
  function monthIsBeforeGestion(ym) {
    const gestionInicio = toDate(GESTION_INICIO);
    if (!gestionInicio) return false;
    const [y, m] = ym.split("-").map(Number);
    const monthEnd = new Date(y, m, 0); // último día del mes
    return monthEnd < gestionInicio;
  }

  const yearData = useMemo(() => {
    return MESES_CORTOS.map((label, idx) => {
      const ym = ymKey(selYear, idx + 1);
      if (monthIsBeforeGestion(ym)) {
        return { mes: label, ocupacion: 0, ocupacionPct: 0, ingresos: 0, gastosFijos: 0, gestion: 0, gastos: 0, rentabilidad: 0, antesGestion: true };
      }
      return {
        mes: label,
        ocupacion: occupancyForMonth(ym),
        ocupacionPct: Math.round(occupancyPctForMonth(ym) * 10) / 10,
        ingresos: Math.round(incomeForMonth(ym)),
        gastosFijos: Math.round(fixedExpensesForMonth(ym)),
        gestion: Math.round(managementFeeForMonth(ym)),
        gastos: Math.round(totalExpensesForMonth(ym)),
        rentabilidad: Math.round(profitabilityForMonth(ym) * 10) / 10,
        antesGestion: false
      };
    });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [tenants, expenses, selYear]);

  const occupancyStats = useMemo(() => {
    const activeMonths = yearData.filter(d => !d.antesGestion);
    const pcts = activeMonths.map(d => d.ocupacionPct);
    const roomMonths = activeMonths.reduce((s, d) => s + d.ocupacion, 0);
    const capacityRoomMonths = TOTAL_HABITACIONES * activeMonths.length;
    return {
      mediaAnual: activeMonths.length ? pcts.reduce((s, p) => s + p, 0) / activeMonths.length : 0,
      roomMonths,
      capacityRoomMonths,
      totalAnual: capacityRoomMonths ? (roomMonths / capacityRoomMonths) * 100 : 0
    };
  }, [yearData]);

  const currentYm = ymKey(now.getFullYear(), now.getMonth() + 1);

  const alerts = useMemo(() => {
    const todayD = toDate(todayISO());
    const impagos = [];
    const finContrato = [];
    const fianzaNoCobrada = [];
    const fianzaNoDevuelta = [];

    tenants.forEach(t => {
      const end = effectiveEnd(t);
      const endD = toDate(end);
      const activeNow = t.activo && overlapsMonth(t, currentYm);

      if (activeNow && !(t.pagos && t.pagos[currentYm])) {
        impagos.push(t);
      }
      if (t.activo && endD) {
        const days = Math.round((endD - todayD) / 86400000);
        if (days >= 0 && days <= 30) {
          finContrato.push({ ...t, diasRestantes: days });
        }
      }
      if (t.activo && !t.fechaPagoFianza) {
        fianzaNoCobrada.push(t);
      }
      const contractEnded = (!t.activo) || (endD && endD < todayD);
      if (contractEnded && t.fechaPagoFianza && !t.fechaDevolucionFianza && !t.fianzaRetenida) {
        fianzaNoDevuelta.push(t);
      }
    });

    finContrato.sort((a, b) => a.diasRestantes - b.diasRestantes);

    /* Sangonera la Seca: renta, luz y agua las paga la inquilina en mano cada mes.
       A partir de julio de 2026, si ya ha pasado el día 5 del mes y no se ha
       marcado como cobrado, avisamos — sin esto es fácil que se pase por alto,
       ya que no hay ningún recibo bancario que lo recuerde. */
    const segundaPagosPendientes = [];
    const gestionInicioD = toDate(GESTION_INICIO);
    const currentYmD = toDate(currentYm + "-01");
    const diaHoy = now.getDate();
    if (gestionInicioD && currentYmD && currentYmD >= gestionInicioD && diaHoy >= 5) {
      const m = segundaMesData(segunda, currentYm);
      if (!m.fechaPagoRenta) segundaPagosPendientes.push({ concepto: "Renta", importe: m.renta });
      if (!m.fechaPagoLuz) segundaPagosPendientes.push({ concepto: "Luz", importe: m.luzImporte });
      if (!m.fechaPagoAgua) segundaPagosPendientes.push({ concepto: "Agua", importe: m.aguaImporte });
    }

    return { impagos, finContrato, fianzaNoCobrada, fianzaNoDevuelta, segundaPagosPendientes };
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [tenants, segunda]);

  const totalAlerts = alerts.impagos.length + alerts.finContrato.length + alerts.fianzaNoCobrada.length + alerts.fianzaNoDevuelta.length + alerts.segundaPagosPendientes.length;
  const incidenciasAbiertasCount = incidencias.filter(i => i.estado !== "cerrada").length;

  /* Fianzas, en cinco estados:
     - pendiente de cobro: inquilino activo que aún no la ha pagado
     - en poder: inquilino activo que la pagó (se devolverá o no cuando se vaya)
     - por devolver: inquilino que ya se fue, la pagó y aún no se le ha devuelto
     - retenida: inquilino que se fue y renunció a ella; se la queda la propietaria definitivamente
     - devuelta: ya devuelta al inquilino */
  const fianzas = useMemo(() => {
    let pendienteCobro = 0, enPoder = 0, porDevolver = 0, retenido = 0, devuelto = 0;
    const listaPorDevolver = [], listaRetenidas = [];
    tenants.forEach(t => {
      const importe = Number(t.fianzaImporte) || 0;
      if (importe <= 0) return;
      if (!t.fechaPagoFianza) { if (t.activo) pendienteCobro += importe; return; } // igual que la alerta: solo inquilinos activos
      if (t.fianzaRetenida) { retenido += importe; listaRetenidas.push(t); return; }
      if (t.fechaDevolucionFianza) { devuelto += importe; return; }
      const seHaIdo = !t.activo || (toDate(effectiveEnd(t)) && toDate(effectiveEnd(t)) < toDate(todayISO()));
      if (seHaIdo) { porDevolver += importe; listaPorDevolver.push(t); }
      else enPoder += importe;
    });
    const fechaSalidaDe = (t) => t.fechaSalida || effectiveEnd(t) || "";
    listaPorDevolver.sort((a, b) => fechaSalidaDe(a).localeCompare(fechaSalidaDe(b)));
    listaRetenidas.sort((a, b) => (b.fechaRetencionFianza || fechaSalidaDe(b)).localeCompare(a.fechaRetencionFianza || fechaSalidaDe(a)));
    return { pendienteCobro, enPoder, porDevolver, retenido, devuelto, listaPorDevolver, listaRetenidas };
  }, [tenants]);

  /* --------------------------- Acciones --------------------------- */

  function shiftMonth(delta) {
    let y = selYear, m = selMonthNum + delta;
    while (m > 12) { m -= 12; y += 1; }
    while (m < 1) { m += 12; y -= 1; }
    setSelectedMonth(ymKey(y, m));
  }

  function openNewTenant() {
    setEditingTenant(emptyTenant());
    setShowForm(true);
  }
  function openNewTenantForRoom(roomNumber) {
    setEditingTenant({ ...emptyTenant(), habitacion: String(roomNumber) });
    setShowForm(true);
  }
  function openEditTenant(t) {
    setEditingTenant({ ...t, pagos: { ...(t.pagos || {}) } });
    setShowForm(true);
  }
  function saveTenant(t) {
    if (!t.habitacion.trim() || !t.nombre.trim()) {
      notify("Indica al menos la habitación y el nombre.");
      return;
    }
    // No permitir dos inquilinos activos en la misma habitación (así se originaron las fichas
    // duplicadas tras renombrar habitaciones).
    if (t.activo !== false) {
      const sobrantes = new Set(fichasActivasSobrantes(tenants).map(p => p.id));
      const ocupante = tenants.find(p => p.id !== t.id && p.activo && !sobrantes.has(p.id) && matchesRoom(p.habitacion, t.habitacion));
      if (ocupante) {
        notify(`La habitación ${t.habitacion} ya la ocupa ${ocupante.nombre} ${ocupante.apellidos || ""}. Libérala primero o elige otra habitación.`.replace(/\s+\./, "."));
        return;
      }
    }
    setTenants(prev => {
      const exists = prev.some(p => p.id === t.id);
      if (exists) return prev.map(p => (p.id === t.id ? t : p));

      // Inquilino nuevo: si por lo que sea llega sin historial (no debería pasar, el
      // formulario ya lo prepara), lo iniciamos aquí como red de seguridad.
      if (!Array.isArray(t.historialRenta) || t.historialRenta.length === 0) {
        const mesInicio = t.fechaInicio ? t.fechaInicio.slice(0, 7) : selectedMonth;
        t = { ...t, historialRenta: [{ desde: mesInicio, importe: Number(t.renta) || 0 }] };
      }
      return [...prev, t];
    });
    setShowForm(false);
    setEditingTenant(null);
    notify("Inquilino guardado.");
  }
  function deleteTenant(id) {
    setTenants(prev => prev.filter(p => p.id !== id));
    setConfirmDelete(null);
    notify("Inquilino eliminado.");
  }
  function openFreeRoom(t) {
    setFechaLiberar(todayISO());
    setDestinoFianza("pendiente");
    setConfirmFree(t);
  }
  // ¿Tiene una fianza cobrada que aún no se ha devuelto ni retenido? Solo entonces se pregunta qué hacer con ella.
  function fianzaPorResolver(t) {
    return (Number(t.fianzaImporte) || 0) > 0 && !!t.fechaPagoFianza && !t.fechaDevolucionFianza && !t.fianzaRetenida;
  }
  function freeRoom(t, fecha, destino = "pendiente") {
    const fechaSalida = fecha || todayISO();
    const cambiosFianza = !fianzaPorResolver(t) ? {}
      : destino === "devuelta" ? { fechaDevolucionFianza: fechaSalida }
      : destino === "retenida" ? { fianzaRetenida: true, fechaRetencionFianza: fechaSalida }
      : {};
    setTenants(prev => prev.map(p => (p.id === t.id ? { ...p, activo: false, fechaSalida, ...cambiosFianza } : p)));
    setConfirmFree(null);
    const textoFianza = !fianzaPorResolver(t) ? ""
      : destino === "devuelta" ? ` Fianza de ${fmtMoney(t.fianzaImporte)} marcada como devuelta.`
      : destino === "retenida" ? ` Fianza de ${fmtMoney(t.fianzaImporte)} retenida: te la quedas tú.`
      : ` Fianza de ${fmtMoney(t.fianzaImporte)} pendiente de devolver.`;
    notify(`Habitación ${t.habitacion} liberada el ${fmtDate(fechaSalida)}. ${t.nombre} pasa al histórico.${textoFianza}`);
  }
  // Si la fianza se devolvió o se retuvo, es que se cobró: en fichas antiguas sin fecha de cobro se toma el inicio del contrato
  const cobroFianza = (p) => p.fechaPagoFianza || p.fechaInicio || todayISO();
  function marcarFianzaDevuelta(t) {
    setTenants(prev => prev.map(p => (p.id === t.id ? { ...p, fechaPagoFianza: cobroFianza(p), fechaDevolucionFianza: todayISO(), fianzaRetenida: false, fechaRetencionFianza: "" } : p)));
    notify(`Fianza de ${t.nombre} (${fmtMoney(t.fianzaImporte)}) marcada como devuelta hoy.`);
  }
  function marcarFianzaRetenida(t) {
    // Se fecha el día en que se fue: es cuando renunció a ella
    setTenants(prev => prev.map(p => (p.id === t.id ? { ...p, fechaPagoFianza: cobroFianza(p), fianzaRetenida: true, fechaRetencionFianza: (!p.activo && p.fechaSalida) || todayISO(), fechaDevolucionFianza: "" } : p)));
    notify(`Fianza de ${t.nombre} (${fmtMoney(t.fianzaImporte)}) retenida: te la quedas tú.`);
  }
  function deshacerFianzaRetenida(t) {
    setTenants(prev => prev.map(p => (p.id === t.id ? { ...p, fianzaRetenida: false, fechaRetencionFianza: "" } : p)));
    notify(`La fianza de ${t.nombre} vuelve a estar pendiente de devolver.`);
  }
  function archivarFichaSobrante(t) {
    setTenants(prev => prev.map(p => (p.id === t.id ? { ...p, activo: false, fechaSalida: p.fechaSalida || todayISO() } : p)));
    notify(`Ficha antigua de ${t.nombre} (hab. ${t.habitacion || "—"}) pasada al histórico.`);
  }
  function reactivateTenant(t) {
    setTenants(prev => prev.map(p => (p.id === t.id ? { ...p, activo: true, fechaSalida: "", fianzaRetenida: false, fechaRetencionFianza: "" } : p)));
    notify(`${t.nombre} vuelve a aparecer como inquilino activo.`);
  }
  function togglePagoQuick(tenantId, ym) {
    setTenants(prev => prev.map(t => {
      if (t.id !== tenantId) return t;
      const pagos = { ...(t.pagos || {}) };
      pagos[ym] = !pagos[ym];
      return { ...t, pagos };
    }));
  }
  function updateExpenseField(ym, field, value) {
    setExpenses(prev => ({ ...prev, [ym]: { ...(prev[ym] || {}), [field]: value } }));
  }
  function updateExpenseItems(ym, field, items) {
    setExpenses(prev => ({ ...prev, [ym]: { ...(prev[ym] || {}), [field]: items } }));
  }

  function updateSegundaDatos(patch) {
    setSegunda(prev => ({ ...prev, datos: { ...prev.datos, ...patch } }));
  }
  function updateSegundaMes(ym, patch) {
    setSegunda(prev => ({
      ...prev,
      meses: { ...prev.meses, [ym]: { ...(prev.meses[ym] || emptySegundaMes()), ...patch } }
    }));
  }
  function updateSegundaItems(ym, field, items) {
    setSegunda(prev => ({
      ...prev,
      meses: { ...prev.meses, [ym]: { ...(prev.meses[ym] || emptySegundaMes()), [field]: items } }
    }));
  }

  function addIncidencia(datos) {
    const nueva = {
      id: uid(),
      titulo: datos.titulo || "",
      descripcion: datos.descripcion || "",
      habitacion: datos.habitacion || "",
      categoria: datos.categoria || "",
      estado: "abierta",
      fechaCreacion: todayISO(),
      fechaCierre: "",
      presupuestoImporte: datos.presupuestoImporte || "",
      presupuestoDoc: null,
    };
    setIncidencias(prev => [nueva, ...prev]);
    notify("Incidencia registrada.");
    return nueva.id;
  }
  function updateIncidencia(id, patch) {
    setIncidencias(prev => prev.map(inc => {
      if (inc.id !== id) return inc;
      const actualizada = { ...inc, ...patch };
      // Si se marca como cerrada y todavia no tenia fecha de cierre, se rellena sola.
      if (patch.estado === "cerrada" && !inc.fechaCierre) actualizada.fechaCierre = todayISO();
      // Si se reabre, se limpia la fecha de cierre anterior.
      if (patch.estado && patch.estado !== "cerrada") actualizada.fechaCierre = "";
      return actualizada;
    }));
  }
  async function deleteIncidencia(id) {
    const inc = incidencias.find(i => i.id === id);
    if (inc?.presupuestoDoc?.path) {
      try { await deleteDoc(inc.presupuestoDoc.path); } catch (e) { /* no bloqueante */ }
    }
    setIncidencias(prev => prev.filter(i => i.id !== id));
    notify("Incidencia eliminada.");
  }
  async function uploadPresupuestoIncidencia(id, file) {
    try {
      const path = `incidencias/${id}/presupuesto/${Date.now()}_${sanitizeFileName(file.name)}`;
      const anterior = incidencias.find(i => i.id === id)?.presupuestoDoc;
      const meta = await uploadDoc(path, file);
      if (anterior?.path) { try { await deleteDoc(anterior.path); } catch (e) { /* no bloqueante */ } }
      updateIncidencia(id, { presupuestoDoc: meta });
      notify("Presupuesto adjuntado.");
    } catch (e) {
      console.error("Error al subir el presupuesto", e);
      notify("No se pudo subir el presupuesto.");
    }
  }
  async function eliminarPresupuestoIncidencia(id) {
    const inc = incidencias.find(i => i.id === id);
    if (inc?.presupuestoDoc?.path) {
      try { await deleteDoc(inc.presupuestoDoc.path); } catch (e) { /* no bloqueante */ }
    }
    updateIncidencia(id, { presupuestoDoc: null });
  }

  async function uploadFacturaGasto(ym, categoria, file) {
    try {
      const path = `gastos/${ym}/${categoria}/${Date.now()}_${sanitizeFileName(file.name)}`;
      const meta = await uploadDoc(path, file);
      setExpenses(prev => {
        const monthData = { ...(prev[ym] || {}) };
        monthData.facturas = { ...(monthData.facturas || {}), [categoria]: meta };
        return { ...prev, [ym]: monthData };
      });
      notify("Factura adjuntada.");
    } catch (e) {
      console.error("Error al subir factura", e);
      notify("No se pudo subir la factura. Comprueba tu conexión.");
    }
  }

  async function deleteFacturaGasto(ym, categoria) {
    const meta = expenses[ym]?.facturas?.[categoria];
    if (!meta) return;
    try {
      await deleteDoc(meta.path);
    } catch (e) {
      console.error("Error al borrar factura", e);
    }
    setExpenses(prev => {
      const monthData = { ...(prev[ym] || {}) };
      const facturas = { ...(monthData.facturas || {}) };
      delete facturas[categoria];
      monthData.facturas = facturas;
      return { ...prev, [ym]: monthData };
    });
    notify("Factura eliminada.");
  }

  async function viewDoc(path) {
    try {
      const url = await getDocSignedUrl(path);
      window.open(url, "_blank", "noopener,noreferrer");
    } catch (e) {
      console.error("Error al abrir documento", e);
      notify("No se pudo abrir el documento.");
    }
  }

  function handleImportClick() {
    fileInputRef.current && fileInputRef.current.click();
  }
  function handleImportFile(e) {
    const file = e.target.files[0];
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (evt) => {
      try {
        const data = new Uint8Array(evt.target.result);
        const wb = XLSX.read(data, { type: "array", cellDates: true });
        const ws = wb.Sheets[wb.SheetNames[0]];
        const rows = XLSX.utils.sheet_to_json(ws, { defval: "" });
        const imported = rows
          .filter(r => String(r["Nombre"] || "").trim() || String(r["Habitacion"] || "").trim())
          .map(r => ({
            ...emptyTenant(),
            habitacion: String(r["Habitacion"] || "").trim(),
            nombre: String(r["Nombre"] || "").trim(),
            apellidos: String(r["Apellidos"] || "").trim(),
            nacionalidad: String(r["Nacionalidad"] || "").trim(),
            telefono: String(r["Telefono"] || "").trim(),
            correo: String(r["Correo"] || "").trim(),
            fechaInicio: parseExcelDate(r["Fecha Inicio Contrato"]) || todayISO(),
            fechaFin: parseExcelDate(r["Fecha Final Contrato"]),
            renovado: truthy(r["Renovado Contrato"]),
            nuevaFechaFin: parseExcelDate(r["Nueva Fecha Fin"]),
            empadronado: truthy(r["Empadronado"]),
            renta: Number(r["Renta"]) || 0,
            observaciones: String(r["Observaciones"] || "").trim()
          }));
        if (imported.length) {
          setTenants(prev => [...prev, ...imported]);
          notify(`Se importaron ${imported.length} inquilino(s). Revisa fianzas y pagos manualmente.`);
        } else {
          notify("No se encontraron filas de inquilinos en el archivo.");
        }
      } catch (err) {
        console.error(err);
        notify("No se pudo leer el archivo. Comprueba que sea el formato esperado.");
      }
      e.target.value = "";
    };
    reader.readAsArrayBuffer(file);
  }
  function handleExport() {
    const rows = tenants.map(t => ({
      "Habitacion": t.habitacion,
      "Nombre": t.nombre,
      "Apellidos": t.apellidos,
      "Nacionalidad": t.nacionalidad,
      "Telefono": t.telefono,
      "Correo": t.correo,
      "Fecha Inicio Contrato": t.fechaInicio,
      "Fecha Final Contrato": t.fechaFin,
      "Renovado Contrato": t.renovado ? "Si" : "No",
      "Nueva Fecha Fin": t.nuevaFechaFin,
      "Empadronado": t.empadronado ? "Si" : "No",
      "Renta": t.renta,
      "Fianza Importe": t.fianzaImporte,
      "Fecha Pago Fianza": t.fechaPagoFianza,
      "Fecha Devolucion Fianza": t.fechaDevolucionFianza,
      "Fianza Retenida": t.fianzaRetenida ? "Si" : "No",
      "Fecha Retencion Fianza": t.fechaRetencionFianza || "",
      "Activo": t.activo ? "Si" : "No",
      "Observaciones": t.observaciones
    }));
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Inquilinos");
    XLSX.writeFile(wb, `inquilinos_${todayISO()}.xlsx`);
  }

  function handleExportHistorico() {
    const rows = tenants
      .filter(t => !t.activo)
      .map(t => ({
        "Habitacion": t.habitacion,
        "Nombre": t.nombre,
        "Apellidos": t.apellidos,
        "Telefono": t.telefono,
        "Correo": t.correo,
        "Fecha Inicio Contrato": t.fechaInicio,
        "Fecha Final Contrato": t.fechaFin,
        "Hubo Prorroga": t.renovado ? "Si" : "No",
        "Fecha Prorroga (Nueva Fecha Fin)": t.nuevaFechaFin,
        "Renta Mensual": t.renta,
        "Empadronado": t.empadronado ? "Si" : "No",
        "Fecha Devolucion Fianza": t.fechaDevolucionFianza,
        "Fianza Retenida": t.fianzaRetenida ? "Si" : "No",
        "Fecha Retencion Fianza": t.fechaRetencionFianza || ""
      }));
    const ws = XLSX.utils.json_to_sheet(rows);
    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Historico");
    XLSX.writeFile(wb, `historico_inquilinos_${todayISO()}.xlsx`);
  }

  if (!authChecked) {
    return (
      <div className="rg-root" style={{ display: "flex", alignItems: "center", justifyContent: "center", height: "100vh" }}>
        <GlobalStyles />
        <div style={{ display: "flex", alignItems: "center", gap: 10, color: "var(--text-dim)" }}>
          <Loader2 size={18} className="rg-spin-el" style={{ animation: "rg-spin 1s linear infinite" }} />
          Comprobando sesión…
        </div>
      </div>
    );
  }

  if (!SUPABASE_CONFIGURED) {
    return (
      <div className="rg-root" style={{ display: "flex", alignItems: "center", justifyContent: "center", height: "100vh", padding: 24 }}>
        <GlobalStyles />
        <div className="rg-card" style={{ maxWidth: 480, padding: 26, textAlign: "center" }}>
          <WifiOff size={26} style={{ color: "var(--warn)", marginBottom: 12 }} />
          <div className="rg-modal-title" style={{ marginBottom: 8 }}>Falta configurar la base de datos</div>
          <p style={{ color: "var(--text-dim)", fontSize: 13.5, lineHeight: 1.6 }}>
            Esta app necesita las variables <code className="rg-mono">VITE_SUPABASE_URL</code> y <code className="rg-mono">VITE_SUPABASE_ANON_KEY</code>
            configuradas en Vercel (Project Settings → Environment Variables) para poder guardar los datos. Sigue la guía <strong>GUIA_SUPABASE.md</strong> incluida en el proyecto.
          </p>
        </div>
      </div>
    );
  }

  if (!session) {
    return <LoginScreen />;
  }

  if (!loaded) {
    return (
      <div className="rg-root" style={{ display: "flex", alignItems: "center", justifyContent: "center", height: "100vh" }}>
        <GlobalStyles />
        <div style={{ display: "flex", alignItems: "center", gap: 10, color: "var(--text-dim)" }}>
          <Loader2 size={18} className="rg-spin-el" style={{ animation: "rg-spin 1s linear infinite" }} />
          Cargando datos…
        </div>
      </div>
    );
  }

  const monthLabel = `${MESES[selMonthNum - 1]} ${selYear}`;

  return (
    <div className="rg-root">
      <GlobalStyles />
      <div className="rg-shell">
        {/* SIDEBAR */}
        <div className="rg-sidebar">
          <div className="rg-brand rg-brand-stack">
            <img src="data:image/png;base64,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" alt="Susalquia" className="rg-brand-logo" />
            <div style={{ fontSize: 9.5, color: "var(--text-dim)", letterSpacing: ".02em", lineHeight: 1.3, marginTop: 6 }}>La forma fácil de gestionar tus alquileres</div>
          </div>

          <button className={`rg-nav-item ${view === "dashboard" ? "active" : ""}`} onClick={() => setView("dashboard")}>
            <Home size={16} /> Dashboard
          </button>
          <button className={`rg-nav-item ${view === "habitaciones" ? "active" : ""}`} onClick={() => setView("habitaciones")}>
            <LayoutGrid size={16} /> Habitaciones
          </button>
          <button className={`rg-nav-item ${view === "inquilinos" ? "active" : ""}`} onClick={() => setView("inquilinos")}>
            <Users size={16} /> Inquilinos
          </button>
          <button className={`rg-nav-item ${view === "gastos" ? "active" : ""}`} onClick={() => setView("gastos")}>
            <Wallet size={16} /> Gastos
          </button>
          <button className={`rg-nav-item ${view === "incidencias" ? "active" : ""}`} onClick={() => setView("incidencias")}>
            <Wrench size={16} /> Incidencias
            {incidenciasAbiertasCount > 0 && <span className="rg-nav-badge">{incidenciasAbiertasCount}</span>}
          </button>
          <button className={`rg-nav-item ${view === "alertas" ? "active" : ""}`} onClick={() => setView("alertas")}>
            <AlertTriangle size={16} /> Alertas
            {totalAlerts > 0 && <span className="rg-nav-badge">{totalAlerts}</span>}
          </button>
          <button className={`rg-nav-item ${view === "historico" ? "active" : ""}`} onClick={() => setView("historico")}>
            <History size={16} /> Histórico
          </button>
          <button className={`rg-nav-item ${view === "segunda" ? "active" : ""}`} onClick={() => setView("segunda")}>
            <Building2 size={16} /> Sangonera la Seca
          </button>

          <div className="rg-sidebar-footer">
            <div className="rg-sidebar-footer-info">
              {connError ? (
                <span className="rg-save-indicator" style={{ color: "var(--danger)" }}><WifiOff size={12} /> Sin conexión con la base de datos</span>
              ) : saving ? (
                <span className="rg-save-indicator"><Loader2 size={12} /> Guardando…</span>
              ) : (
                <span className="rg-save-indicator"><Check size={12} color="var(--ok)" /> Datos guardados en la nube</span>
              )}
              <button className="rg-icon-btn" style={{ marginTop: 4 }} onClick={() => loadFromServer()} title="Refrescar datos">
                <RefreshCw size={12} /> <span style={{ fontSize: 11 }}>Refrescar</span>
              </button>
              {session?.user?.email && (
                <div style={{ fontSize: 10.5, color: "var(--text-dim)", marginTop: 10, overflow: "hidden", textOverflow: "ellipsis", whiteSpace: "nowrap" }} title={session.user.email}>
                  {session.user.email}
                </div>
              )}
            </div>
            <button className="rg-icon-btn rg-logout-btn" onClick={handleSignOut} title="Cerrar sesión">
              <LogOut size={14} /> <span style={{ fontSize: 11 }}>Cerrar sesión</span>
            </button>
          </div>
        </div>

        {/* MAIN */}
        <div className="rg-main">
          {view === "dashboard" && (
            <DashboardView
              monthLabel={monthLabel} selectedMonth={selectedMonth} shiftMonth={shiftMonth}
              incomeForMonth={incomeForMonth} fixedExpensesForMonth={fixedExpensesForMonth}
              managementFeeForMonth={managementFeeForMonth} totalExpensesForMonth={totalExpensesForMonth}
              netProfitForMonth={netProfitForMonth} profitabilityForMonth={profitabilityForMonth}
              yearData={yearData} fianzas={fianzas} occupancyStats={occupancyStats} ocupadasHoy={ROOM_LABELS.filter(label => tenants.some(t => t.activo && matchesRoom(t.habitacion, label))).length}
              selYear={selYear} incomeEmpadronadosForYear={incomeEmpadronadosForYear}
              irpfReduccion={irpfReduccion} setIrpfReduccion={setIrpfReduccion}
              onFianzaDevuelta={marcarFianzaDevuelta} onFianzaRetenida={marcarFianzaRetenida} onFianzaDeshacer={deshacerFianzaRetenida}
              onSelectTenant={openEditTenant}
            />
          )}

          {view === "habitaciones" && (
            <HabitacionesView
              tenants={tenants} selectedMonth={selectedMonth}
              onEdit={openEditTenant} onFree={openFreeRoom} onAddForRoom={openNewTenantForRoom}
            />
          )}

          {view === "inquilinos" && (
            <InquilinosView
              tenants={tenants} selectedMonth={selectedMonth} shiftMonth={shiftMonth} monthLabel={monthLabel}
              onNew={openNewTenant} onEdit={openEditTenant} onDelete={setConfirmDelete}
              onFree={openFreeRoom} onTogglePago={togglePagoQuick} onArchivarSobrante={archivarFichaSobrante}
              onImportClick={handleImportClick} onExport={handleExport}
            />
          )}

          {view === "gastos" && (
            <GastosView
              selectedMonth={selectedMonth} monthLabel={monthLabel} shiftMonth={shiftMonth}
              expenses={expenses} updateExpenseField={updateExpenseField} updateExpenseItems={updateExpenseItems}
              incomeForMonth={incomeForMonth} fixedExpensesForMonth={fixedExpensesForMonth}
              managementFeeForMonth={managementFeeForMonth} totalExpensesForMonth={totalExpensesForMonth}
              netProfitForMonth={netProfitForMonth} yearData={yearData} selYear={selYear}
              onUploadFactura={uploadFacturaGasto} onDeleteFactura={deleteFacturaGasto} onViewDoc={viewDoc}
              updateGestionConfig={updateGestionConfig}
            />
          )}

          {view === "incidencias" && (
            <IncidenciasView
              incidencias={incidencias} ubicaciones={INCIDENCIA_UBICACIONES}
              onAdd={addIncidencia} onUpdate={updateIncidencia} onDelete={deleteIncidencia}
              onUploadPresupuesto={uploadPresupuestoIncidencia} onEliminarPresupuesto={eliminarPresupuestoIncidencia}
              onViewDoc={viewDoc}
            />
          )}

          {view === "alertas" && (
            <AlertasView alerts={alerts} onSelectTenant={openEditTenant} />
          )}

          {view === "historico" && (
            <HistoricoView tenants={tenants} onEdit={openEditTenant} onExport={handleExportHistorico} onReactivate={reactivateTenant} onDelete={setConfirmDelete}
              onFianzaDevuelta={marcarFianzaDevuelta} onFianzaRetenida={marcarFianzaRetenida} onFianzaDeshacer={deshacerFianzaRetenida} />
          )}

          {view === "segunda" && (
            <SegundaViviendaView
              segunda={segunda} selectedMonth={selectedMonth} monthLabel={monthLabel} shiftMonth={shiftMonth} selYear={selYear}
              onUpdateDatos={updateSegundaDatos} onUpdateMes={updateSegundaMes} onUpdateItems={updateSegundaItems}
            />
          )}
        </div>
      </div>

      <button className="rg-mobile-logout" onClick={handleSignOut}>
        <LogOut size={15} /> Cerrar sesión
      </button>

      <input ref={fileInputRef} type="file" accept=".xlsx,.xls,.csv" style={{ display: "none" }} onChange={handleImportFile} />

      {showForm && editingTenant && (
        <TenantFormModal
          tenant={editingTenant}
          onCancel={() => { setShowForm(false); setEditingTenant(null); }}
          onSave={saveTenant}
          notify={notify}
          onViewDoc={viewDoc}
          selectedMonth={selectedMonth}
          onGenerarRecibo={obtenerOAsignarNumeroRecibo}
          tenants={tenants}
        />
      )}

      {confirmDelete && (
        <div className="rg-modal-overlay" onClick={() => setConfirmDelete(null)}>
          <div className="rg-modal rg-confirm-box" onClick={(e) => e.stopPropagation()}>
            <div className="rg-modal-title" style={{ marginBottom: 10 }}>¿Eliminar inquilino?</div>
            <p style={{ color: "var(--text-dim)", fontSize: 13.5, marginBottom: 18 }}>
              Se eliminará permanentemente a <strong style={{ color: "var(--text)" }}>{confirmDelete.nombre} {confirmDelete.apellidos}</strong> y su historial de pagos. Esta acción no se puede deshacer.
            </p>
            <div style={{ display: "flex", gap: 10, justifyContent: "flex-end" }}>
              <button className="rg-btn rg-btn-ghost" onClick={() => setConfirmDelete(null)}>Cancelar</button>
              <button className="rg-btn rg-btn-danger" onClick={() => deleteTenant(confirmDelete.id)}>Eliminar</button>
            </div>
          </div>
        </div>
      )}

      {confirmFree && (
        <div className="rg-modal-overlay" onClick={() => setConfirmFree(null)}>
          <div className="rg-modal rg-confirm-box" onClick={(e) => e.stopPropagation()}>
            <div className="rg-modal-title" style={{ marginBottom: 10 }}>¿Liberar habitación {confirmFree.habitacion}?</div>
            <p style={{ color: "var(--text-dim)", fontSize: 13.5, marginBottom: 18 }}>
              <strong style={{ color: "var(--text)" }}>{confirmFree.nombre} {confirmFree.apellidos}</strong> desaparecerá del listado de inquilinos activos
              y pasará al <strong style={{ color: "var(--text)" }}>Histórico</strong>, con todos sus datos guardados. La habitación quedará libre
              para dar de alta a un nuevo inquilino con una ficha en blanco. Puedes deshacerlo desde el Histórico si lo necesitas.
            </p>
            <div style={{ marginBottom: 18 }}>
              <DateField label="Día de salida del inquilino" value={fechaLiberar} onChange={setFechaLiberar} />
              <div style={{ fontSize: 11.5, color: "var(--text-dim)", marginTop: 4 }}>
                Por defecto, hoy. El calendario contará la habitación ocupada hasta este día y libre a partir del siguiente.
              </div>
            </div>
            {fianzaPorResolver(confirmFree) ? (
              <div style={{ marginBottom: 18 }}>
                <label className="rg-label">¿Qué pasa con la fianza de {fmtMoney(confirmFree.fianzaImporte)}?</label>
                <div className="rg-fianza-opciones">
                  {[
                    { v: "pendiente", t: "La tengo que devolver", d: "Queda apuntada en «Fianzas por devolver» hasta que la marques como devuelta." },
                    { v: "devuelta", t: "Ya la he devuelto", d: "Se marca como devuelta con el día de salida." },
                    { v: "retenida", t: "Me la quedo: ha renunciado a ella", d: "Se fue sin avisar o renunció a la fianza. Pasa a «Fianzas retenidas» y ya no se devuelve." },
                  ].map(o => (
                    <label key={o.v} className={`rg-fianza-opcion${destinoFianza === o.v ? " activa" : ""}`}>
                      <input type="radio" name="destinoFianza" value={o.v} checked={destinoFianza === o.v} onChange={() => setDestinoFianza(o.v)} />
                      <span>
                        <strong>{o.t}</strong>
                        <span className="rg-fianza-opcion-sub">{o.d}</span>
                      </span>
                    </label>
                  ))}
                </div>
              </div>
            ) : (Number(confirmFree.fianzaImporte) || 0) > 0 && !confirmFree.fechaPagoFianza ? (
              <p style={{ color: "var(--text-dim)", fontSize: 12.5, marginTop: -6, marginBottom: 18 }}>
                Este inquilino no tiene la fianza marcada como cobrada, así que no hay nada que devolver ni retener.
              </p>
            ) : null}
            <div style={{ display: "flex", gap: 10, justifyContent: "flex-end" }}>
              <button className="rg-btn rg-btn-ghost" onClick={() => setConfirmFree(null)}>Cancelar</button>
              <button className="rg-btn" disabled={!fechaLiberar} onClick={() => freeRoom(confirmFree, fechaLiberar, destinoFianza)}>Liberar habitación</button>
            </div>
          </div>
        </div>
      )}

      {toast && <div className="rg-toast">{toast}</div>}
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Selector de mes reutilizable                                        */
/* ------------------------------------------------------------------ */

function MonthPicker({ monthLabel, shiftMonth }) {
  return (
    <div className="rg-month-picker">
      <button className="rg-icon-btn" onClick={() => shiftMonth(-1)} aria-label="Mes anterior"><ChevronLeft size={16} /></button>
      <span className="rg-mono">{monthLabel}</span>
      <button className="rg-icon-btn" onClick={() => shiftMonth(1)} aria-label="Mes siguiente"><ChevronRight size={16} /></button>
    </div>
  );
}

function YearPicker({ year, onChange }) {
  return (
    <div className="rg-month-picker">
      <button className="rg-icon-btn" onClick={() => onChange(year - 1)} aria-label="Año anterior"><ChevronLeft size={16} /></button>
      <span className="rg-mono">{year}</span>
      <button className="rg-icon-btn" onClick={() => onChange(year + 1)} aria-label="Año siguiente"><ChevronRight size={16} /></button>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Selector de fecha desplegable (día / mes / año, próximos 25 años)    */
/* ------------------------------------------------------------------ */

function DateField({ label, value, onChange }) {
  const now = new Date();
  const minYear = now.getFullYear() - 2;
  const maxYear = now.getFullYear() + 25;
  const years = [];
  for (let y = minYear; y <= maxYear; y++) years.push(y);

  const d = value ? toDate(value) : null;
  const day = d ? d.getDate() : "";
  const month = d ? d.getMonth() + 1 : "";
  const year = d ? d.getFullYear() : "";

  const dayCount = (month && year) ? daysInMonth(Number(year), Number(month)) : 31;
  const days = Array.from({ length: dayCount }, (_, i) => i + 1);

  function update(newDay, newMonth, newYear) {
    if (!newDay || !newMonth || !newYear) { onChange(""); return; }
    const maxDay = daysInMonth(newYear, newMonth);
    const safeDay = Math.min(newDay, maxDay);
    onChange(`${newYear}-${pad2(newMonth)}-${pad2(safeDay)}`);
  }

  return (
    <div className="rg-field">
      <label className="rg-label">{label}</label>
      <div style={{ display: "flex", gap: 6, alignItems: "center" }}>
        <select
          className="rg-select"
          value={day}
          onChange={(e) => update(Number(e.target.value), month || now.getMonth() + 1, year || now.getFullYear())}
        >
          <option value="">Día</option>
          {days.map(dd => <option key={dd} value={dd}>{dd}</option>)}
        </select>
        <select
          className="rg-select"
          value={month}
          onChange={(e) => update(day || 1, Number(e.target.value), year || now.getFullYear())}
        >
          <option value="">Mes</option>
          {MESES.map((m, idx) => <option key={m} value={idx + 1}>{m}</option>)}
        </select>
        <select
          className="rg-select"
          value={year}
          onChange={(e) => update(day || 1, month || now.getMonth() + 1, Number(e.target.value))}
        >
          <option value="">Año</option>
          {years.map(y => <option key={y} value={y}>{y}</option>)}
        </select>
        {value && (
          <button type="button" className="rg-icon-btn" onClick={() => onChange("")} title="Borrar fecha">
            <X size={13} />
          </button>
        )}
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Dashboard                                                            */
/* ------------------------------------------------------------------ */

function DashboardView({ monthLabel, selectedMonth, shiftMonth, incomeForMonth, fixedExpensesForMonth, managementFeeForMonth, totalExpensesForMonth, netProfitForMonth, profitabilityForMonth, yearData, fianzas, occupancyStats, ocupadasHoy, selYear, incomeEmpadronadosForYear, irpfReduccion, setIrpfReduccion, onFianzaDevuelta, onFianzaRetenida, onFianzaDeshacer, onSelectTenant }) {
  const ingresos = incomeForMonth(selectedMonth);
  const gastosFijosMes = fixedExpensesForMonth(selectedMonth);
  const gestionMes = managementFeeForMonth(selectedMonth);
  const beneficio = netProfitForMonth(selectedMonth);
  const rentabilidad = profitabilityForMonth(selectedMonth);
  const ocupacionMesPct = occupancyForMonthPct(selectedMonth, yearData);
  const ingresosAcumulados = yearData.reduce((s, d) => s + d.ingresos, 0);
  const gastosFijosAcumulados = yearData.reduce((s, d) => s + d.gastosFijos, 0);
  const gestionAcumulada = yearData.reduce((s, d) => s + d.gestion, 0);
  const diferenciaAcumulada = ingresosAcumulados - gastosFijosAcumulados - gestionAcumulada;
  const chartData = yearData.filter(d => !d.antesGestion);

  const tooltipStyle = { background: "#ffffff", border: "1px solid #e2dfd7", borderRadius: 8, fontSize: 12, color: "#0f1424", boxShadow: "0 6px 18px rgba(15,20,36,.1)" };

  return (
    <>
      <div className="rg-topbar">
        <div>
          <h1 className="rg-h1">Panorama general</h1>
          <div className="rg-sub">Resumen económico y de ocupación</div>
        </div>
        <MonthPicker monthLabel={monthLabel} shiftMonth={shiftMonth} />
      </div>

      <div className="rg-grid-cards cols-5">
        <div className="rg-card rg-stat">
          <div className="rg-stat-label">Ingresos cobrados</div>
          <div className="rg-stat-value" style={{ color: "var(--ok)" }}>{fmtMoney(ingresos)}</div>
        </div>
        <div className="rg-card rg-stat">
          <div className="rg-stat-label">Gastos (sin gestión)</div>
          <div className="rg-stat-value" style={{ color: "var(--danger)" }}>{fmtMoney(gastosFijosMes)}</div>
        </div>
        <div className="rg-card rg-stat">
          <div className="rg-stat-label">Gestión a pagar</div>
          <div className="rg-stat-value" style={{ color: "var(--warn)" }}>{fmtMoney(gestionMes)}</div>
        </div>
        <div className="rg-card rg-stat">
          <div className="rg-stat-label">Ingresos − Gastos</div>
          <div className="rg-stat-value" style={{ color: beneficio >= 0 ? "var(--ok)" : "var(--danger)" }}>{fmtMoney(beneficio)}</div>
        </div>
        <div className="rg-card rg-stat">
          <div className="rg-stat-label">Rentabilidad neta</div>
          <div className="rg-stat-value" style={{ color: "var(--accent)" }}>{rentabilidad.toFixed(1)}%</div>
        </div>
      </div>

      <div className="rg-grid-cards">
        <div className="rg-card rg-stat" style={{ borderColor: "var(--ok)" }}>
          <div className="rg-stat-label">Ingresos acumulados del año {selYear}</div>
          <div className="rg-stat-value" style={{ color: "var(--ok)" }}>{fmtMoney(ingresosAcumulados)}</div>
        </div>
        <div className="rg-card rg-stat" style={{ borderColor: "var(--danger)" }}>
          <div className="rg-stat-label">Gastos acumulados (sin gestión)</div>
          <div className="rg-stat-value" style={{ color: "var(--danger)" }}>{fmtMoney(gastosFijosAcumulados)}</div>
        </div>
        <div className="rg-card rg-stat" style={{ borderColor: "var(--warn)" }}>
          <div className="rg-stat-label">Gestión acumulada del año</div>
          <div className="rg-stat-value" style={{ color: "var(--warn)" }}>{fmtMoney(gestionAcumulada)}</div>
        </div>
        <div className="rg-card rg-stat" style={{ borderColor: "var(--accent)" }}>
          <div className="rg-stat-label">Diferencia acumulada del año</div>
          <div className="rg-stat-value" style={{ color: diferenciaAcumulada >= 0 ? "var(--ok)" : "var(--danger)" }}>{fmtMoney(diferenciaAcumulada)}</div>
        </div>
      </div>

      <div className="rg-grid-cards cols-3">
        <div className="rg-card rg-stat">
          <div className="rg-stat-label">Ocupación este mes ({TOTAL_HABITACIONES} hab.)</div>
          <div className="rg-stat-value" style={{ color: "var(--accent)" }}>{ocupacionMesPct.toFixed(1)}%</div>
          <div style={{ fontSize: 11, color: "var(--text-dim)", marginTop: 4 }}>
            Según los días ocupados del mes · hoy: {ocupadasHoy} de {TOTAL_HABITACIONES} ocupadas
          </div>
        </div>
        <div className="rg-card rg-stat">
          <div className="rg-stat-label">Ocupación media anual {selYear}</div>
          <div className="rg-stat-value" style={{ color: "var(--accent)" }}>{occupancyStats.mediaAnual.toFixed(1)}%</div>
        </div>
        <div className="rg-card rg-stat">
          <div className="rg-stat-label">Ocupación total del año</div>
          <div className="rg-stat-value" style={{ color: "var(--accent)" }}>{occupancyStats.totalAnual.toFixed(1)}%</div>
          <div style={{ fontSize: 11, color: "var(--text-dim)", marginTop: 4 }}>{Math.round(occupancyStats.roomMonths * 10) / 10} de {occupancyStats.capacityRoomMonths} habitación-mes</div>
        </div>
      </div>

      <div className="rg-grid-cards cols-5">
        <div className="rg-card rg-stat">
          <div className="rg-stat-label">Fianzas pendientes de cobro</div>
          <div className="rg-stat-value" style={{ color: "var(--info)" }}>{fmtMoney(fianzas.pendienteCobro)}</div>
        </div>
        <div className="rg-card rg-stat">
          <div className="rg-stat-label">Fianzas en poder (inquilinos actuales)</div>
          <div className="rg-stat-value" style={{ color: "var(--text)" }}>{fmtMoney(fianzas.enPoder)}</div>
        </div>
        <div className="rg-card rg-stat" style={fianzas.porDevolver > 0 ? { borderColor: "var(--warn)" } : undefined}>
          <div className="rg-stat-label">Fianzas por devolver</div>
          <div className="rg-stat-value" style={{ color: "var(--warn)" }}>{fmtMoney(fianzas.porDevolver)}</div>
          <div style={{ fontSize: 11, color: "var(--text-dim)", marginTop: 4 }}>{fianzas.listaPorDevolver.length} {fianzas.listaPorDevolver.length === 1 ? "inquilino que ya se fue" : "inquilinos que ya se fueron"}</div>
        </div>
        <div className="rg-card rg-stat" style={fianzas.retenido > 0 ? { borderColor: "var(--ok)" } : undefined}>
          <div className="rg-stat-label">Fianzas retenidas (renuncias)</div>
          <div className="rg-stat-value" style={{ color: "var(--ok)" }}>{fmtMoney(fianzas.retenido)}</div>
          <div style={{ fontSize: 11, color: "var(--text-dim)", marginTop: 4 }}>Acumulado · {fianzas.listaRetenidas.length} {fianzas.listaRetenidas.length === 1 ? "renuncia" : "renuncias"}</div>
        </div>
        <div className="rg-card rg-stat">
          <div className="rg-stat-label">Fianzas devueltas</div>
          <div className="rg-stat-value" style={{ color: "var(--text-dim)" }}>{fmtMoney(fianzas.devuelto)}</div>
        </div>
      </div>

      {(fianzas.listaPorDevolver.length > 0 || fianzas.listaRetenidas.length > 0) && (
        <div className="rg-fianzas-cols">
          <div className="rg-card" style={{ padding: 16 }}>
            <div className="rg-chart-title" style={{ padding: 0 }}>Fianzas por devolver</div>
            <div style={{ fontSize: 12, color: "var(--text-dim)", marginBottom: 8 }}>Inquilinos que ya se fueron y a los que aún les debes la fianza.</div>
            {fianzas.listaPorDevolver.length === 0 ? (
              <div style={{ fontSize: 13, color: "var(--text-dim)", padding: "8px 0" }}>No debes ninguna fianza.</div>
            ) : (
              <ul className="rg-fianzas-lista">
                {fianzas.listaPorDevolver.map(t => (
                  <li key={t.id}>
                    <span style={{ flex: 1, minWidth: 0, cursor: "pointer" }} onClick={() => onSelectTenant(t)}>
                      <strong>{t.nombre} {t.apellidos}</strong>
                      <span style={{ display: "block", fontSize: 11.5, color: "var(--text-dim)" }}>Hab. {t.habitacion || "—"} · salió el {fmtDate(t.fechaSalida || effectiveEnd(t))}</span>
                    </span>
                    <span className="rg-mono" style={{ fontWeight: 700 }}>{fmtMoney(t.fianzaImporte)}</span>
                    <button className="rg-btn rg-btn-ghost" style={{ fontSize: 12, padding: "5px 10px" }} onClick={() => onFianzaDevuelta(t)} title="Marcar como devuelta hoy">Devuelta</button>
                    <button className="rg-btn rg-btn-ghost" style={{ fontSize: 12, padding: "5px 10px" }} onClick={() => onFianzaRetenida(t)} title="Ha renunciado: te la quedas">Me la quedo</button>
                  </li>
                ))}
              </ul>
            )}
            <div className="rg-fianzas-total"><span>Total por devolver</span><span className="rg-mono" style={{ color: "var(--warn)" }}>{fmtMoney(fianzas.porDevolver)}</span></div>
          </div>
          <div className="rg-card" style={{ padding: 16 }}>
            <div className="rg-chart-title" style={{ padding: 0 }}>Fianzas retenidas por renuncia</div>
            <div style={{ fontSize: 12, color: "var(--text-dim)", marginBottom: 8 }}>Inquilinos que se fueron renunciando a la fianza. Son tuyas definitivamente.</div>
            {fianzas.listaRetenidas.length === 0 ? (
              <div style={{ fontSize: 13, color: "var(--text-dim)", padding: "8px 0" }}>Todavía no hay ninguna.</div>
            ) : (
              <ul className="rg-fianzas-lista">
                {fianzas.listaRetenidas.map(t => (
                  <li key={t.id}>
                    <span style={{ flex: 1, minWidth: 0, cursor: "pointer" }} onClick={() => onSelectTenant(t)}>
                      <strong>{t.nombre} {t.apellidos}</strong>
                      <span style={{ display: "block", fontSize: 11.5, color: "var(--text-dim)" }}>Hab. {t.habitacion || "—"} · retenida el {fmtDate(t.fechaRetencionFianza || t.fechaSalida || effectiveEnd(t))}</span>
                    </span>
                    <span className="rg-mono" style={{ fontWeight: 700, color: "var(--ok)" }}>{fmtMoney(t.fianzaImporte)}</span>
                    <button className="rg-btn rg-btn-ghost" style={{ fontSize: 12, padding: "5px 10px" }} onClick={() => onFianzaDeshacer(t)} title="Volver a «por devolver»">Deshacer</button>
                  </li>
                ))}
              </ul>
            )}
            <div className="rg-fianzas-total"><span>Total retenido (acumulado)</span><span className="rg-mono" style={{ color: "var(--ok)" }}>{fmtMoney(fianzas.retenido)}</span></div>
          </div>
        </div>
      )}

      <div className="rg-card rg-chart-card">
        <div className="rg-chart-title">Ocupación por mes (%) · {selYear}</div>
        <ResponsiveContainer width="100%" height={220}>
          <BarChart data={chartData} margin={{ top: 6, right: 16, left: -18, bottom: 0 }}>
            <CartesianGrid stroke="#e2dfd7" vertical={false} />
            <XAxis dataKey="mes" tick={{ fill: "#5b6275", fontSize: 11 }} axisLine={{ stroke: "#e2dfd7" }} tickLine={false} />
            <YAxis domain={[0, 100]} unit="%" tick={{ fill: "#5b6275", fontSize: 11 }} axisLine={false} tickLine={false} />
            <Tooltip contentStyle={tooltipStyle} cursor={{ fill: "#f1efe9" }} formatter={(v, n, p) => [`${v}% (${p.payload.ocupacion}/${TOTAL_HABITACIONES} hab.)`, "Ocupación"]} />
            <Bar dataKey="ocupacionPct" name="Ocupación" fill="#2f6fed" radius={[4, 4, 0, 0]} />
          </BarChart>
        </ResponsiveContainer>
      </div>

      <div className="rg-card rg-chart-card">
        <div className="rg-chart-title">Ingresos vs. gastos · {selYear}</div>
        <ResponsiveContainer width="100%" height={220}>
          <BarChart data={chartData} margin={{ top: 6, right: 16, left: -18, bottom: 0 }}>
            <CartesianGrid stroke="#e2dfd7" vertical={false} />
            <XAxis dataKey="mes" tick={{ fill: "#5b6275", fontSize: 11 }} axisLine={{ stroke: "#e2dfd7" }} tickLine={false} />
            <YAxis tick={{ fill: "#5b6275", fontSize: 11 }} axisLine={false} tickLine={false} />
            <Tooltip contentStyle={tooltipStyle} cursor={{ fill: "#f1efe9" }} formatter={(v) => fmtMoney(v)} />
            <Bar dataKey="ingresos" name="Ingresos" fill="#16a34a" radius={[4, 4, 0, 0]} />
            <Bar dataKey="gastos" name="Gastos" fill="#dc2626" radius={[4, 4, 0, 0]} />
          </BarChart>
        </ResponsiveContainer>
      </div>

      <div className="rg-card rg-chart-card">
        <div className="rg-chart-title">Rentabilidad neta (%) · {selYear}</div>
        <ResponsiveContainer width="100%" height={220}>
          <LineChart data={chartData} margin={{ top: 6, right: 16, left: -18, bottom: 0 }}>
            <CartesianGrid stroke="#e2dfd7" vertical={false} />
            <XAxis dataKey="mes" tick={{ fill: "#5b6275", fontSize: 11 }} axisLine={{ stroke: "#e2dfd7" }} tickLine={false} />
            <YAxis tick={{ fill: "#5b6275", fontSize: 11 }} axisLine={false} tickLine={false} unit="%" />
            <Tooltip contentStyle={tooltipStyle} formatter={(v) => `${v}%`} />
            <Line type="monotone" dataKey="rentabilidad" name="Rentabilidad" stroke="#2f6fed" strokeWidth={2.5} dot={{ r: 3, fill: "#2f6fed" }} />
          </LineChart>
        </ResponsiveContainer>
      </div>

      <IrpfEstimateCard
        selYear={selYear}
        incomeEmpadronadosForYear={incomeEmpadronadosForYear}
        irpfReduccion={irpfReduccion}
        setIrpfReduccion={setIrpfReduccion}
      />
    </>
  );
}

function occupancyForMonthPct(ym, yearData) {
  const mesIdx = Number(ym.split("-")[1]) - 1;
  const entry = yearData[mesIdx];
  return entry ? entry.ocupacionPct : 0;
}

/* ------------------------------------------------------------------ */
/* Estimación de IRPF sobre ingresos de inquilinos empadronados         */
/* ------------------------------------------------------------------ */

function IrpfEstimateCard({ selYear, incomeEmpadronadosForYear, irpfReduccion, setIrpfReduccion }) {
  const ingresosBrutos = incomeEmpadronadosForYear(selYear);
  const rendimientoReducido = ingresosBrutos * (1 - irpfReduccion);
  const cuotaEstimada = calcIrpfProgresivo(rendimientoReducido);
  const tipoMedio = rendimientoReducido > 0 ? (cuotaEstimada / rendimientoReducido) * 100 : 0;

  return (
    <div className="rg-card rg-chart-card" style={{ paddingBottom: 20 }}>
      <div className="rg-chart-title">Estimación de IRPF · Inquilinos empadronados · {selYear}</div>
      <div style={{ padding: "0 16px" }}>
        <div className="rg-field" style={{ maxWidth: 460 }}>
          <label className="rg-label">Reducción aplicable sobre el rendimiento (Art. 23.2 LIRPF)</label>
          <select className="rg-select" value={irpfReduccion} onChange={(e) => setIrpfReduccion(Number(e.target.value))}>
            {REDUCCIONES_ALQUILER.map(r => <option key={r.value} value={r.value}>{r.label}</option>)}
          </select>
        </div>

        <div className="rg-grid-cards cols-3" style={{ marginTop: 8, marginBottom: 8 }}>
          <div className="rg-card rg-stat">
            <div className="rg-stat-label">Ingresos declarables (empadronados)</div>
            <div className="rg-stat-value">{fmtMoney(ingresosBrutos)}</div>
          </div>
          <div className="rg-card rg-stat">
            <div className="rg-stat-label">Rendimiento neto reducido</div>
            <div className="rg-stat-value" style={{ color: "var(--accent)" }}>{fmtMoney(rendimientoReducido)}</div>
          </div>
          <div className="rg-card rg-stat">
            <div className="rg-stat-label">Cuota IRPF estimada</div>
            <div className="rg-stat-value" style={{ color: "var(--danger)" }}>{fmtMoney(cuotaEstimada)}</div>
          </div>
        </div>

        <div style={{ fontSize: 12.5, color: "var(--text-dim)", marginBottom: 4 }}>
          Tipo medio aplicado sobre el rendimiento reducido: <strong className="rg-mono" style={{ color: "var(--text)" }}>{tipoMedio.toFixed(1)}%</strong>
        </div>

        <div style={{ fontSize: 11.5, color: "var(--text-dim)", lineHeight: 1.6, marginTop: 12, borderTop: "1px solid var(--border)", paddingTop: 12 }}>
          <strong style={{ color: "var(--warn)" }}>Esto es solo una estimación orientativa</strong>, no una declaración de la renta:
          se calcula con la escala combinada (estatal + autonómica) de referencia del IRPF 2025/2026, aplicada como si este fuera tu único ingreso del año.
          En la práctica se suma al resto de tus rentas (trabajo, pensión, etc.) y tributa según tu tipo marginal real; además, el tipo autonómico
          exacto depende de tu Comunidad Autónoma. La reducción del alquiler de habitaciones solo aplica si constituye la vivienda habitual y
          permanente del inquilino, y legalmente todos los ingresos por alquiler deben declararse con independencia de si el inquilino está
          empadronado o no. Consulta con un asesor fiscal o gestor antes de presentar tu declaración.
        </div>
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Inquilinos                                                           */
/* ------------------------------------------------------------------ */

function InquilinosView({ tenants, selectedMonth, shiftMonth, monthLabel, onNew, onEdit, onDelete, onFree, onTogglePago, onImportClick, onExport, onArchivarSobrante }) {
  const sobrantes = fichasActivasSobrantes(tenants);
  const idsSobrantes = new Set(sobrantes.map(t => t.id));
  const activos = tenants.filter(t => t.activo && !idsSobrantes.has(t.id));
  const [showSobrantes, setShowSobrantes] = useState(false);
  const sorted = [...activos].sort((a, b) => String(a.habitacion).localeCompare(String(b.habitacion), "es", { numeric: true }));
  const [showWhatsApp, setShowWhatsApp] = useState(false);

  return (
    <>
      <div className="rg-topbar">
        <div>
          <h1 className="rg-h1">Inquilinos</h1>
          <div className="rg-sub">{activos.length} inquilino(s) activo(s) ahora mismo</div>
        </div>
        <div style={{ display: "flex", gap: 10, alignItems: "center", flexWrap: "wrap" }}>
          <MonthPicker monthLabel={monthLabel} shiftMonth={shiftMonth} />
          <button className="rg-btn rg-btn-ghost" onClick={onImportClick}><Upload size={14} /> Importar</button>
          <button className="rg-btn rg-btn-ghost" onClick={onExport}><Download size={14} /> Exportar</button>
          <button className="rg-btn rg-btn-ghost" onClick={() => setShowWhatsApp(true)} disabled={sorted.length === 0}><MessageCircle size={14} /> WhatsApp a todos</button>
          <button className="rg-btn" onClick={onNew}><Plus size={15} /> Nuevo inquilino</button>
        </div>
      </div>

      <div style={{ fontSize: 12.5, color: "var(--text-dim)", marginBottom: 14 }}>
        💡 Para dar de alta un inquilino nuevo en una habitación concreta, o para liberar una habitación cuando alguien se va, te resultará más cómodo usar la sección <strong style={{ color: "var(--text)" }}>Habitaciones</strong>.
      </div>

      {sobrantes.length > 0 && (
        <div className="rg-card" style={{ padding: "12px 16px", marginBottom: 14, borderColor: "var(--danger)", display: "flex", alignItems: "center", gap: 12, flexWrap: "wrap" }}>
          <AlertTriangle size={16} style={{ color: "var(--danger)" }} />
          <div style={{ flex: 1, fontSize: 13 }}>
            Hay {sobrantes.length} ficha(s) antigua(s) activa(s) que no corresponden a lo que muestran las Habitaciones. No aparecen en esta lista.
          </div>
          <button className="rg-btn rg-btn-ghost" onClick={() => setShowSobrantes(true)}>Revisar</button>
        </div>
      )}

      <div className="rg-card">
        {sorted.length === 0 ? (
          <div className="rg-empty">
            <Users size={30} />
            <div>No hay inquilinos activos ahora mismo.</div>
            <div style={{ fontSize: 12, marginTop: 4 }}>Añade uno nuevo, importa tu Excel, o revisa la sección Habitaciones.</div>
          </div>
        ) : (
          <div className="rg-table-wrap">
            <table className="rg-table">
              <thead>
                <tr>
                  <th>Hab.</th>
                  <th>Inquilino</th>
                  <th>Empadronado</th>
                  <th>Renta</th>
                  <th>Fin contrato</th>
                  <th>Pago {monthLabel.split(" ")[0]}</th>
                  <th></th>
                </tr>
              </thead>
              <tbody>
                {sorted.map(t => {
                  const end = effectiveEnd(t);
                  const paid = !!(t.pagos && t.pagos[selectedMonth]);
                  const overlapsThisMonth = overlapsMonth(t, selectedMonth);
                  return (
                    <tr key={t.id}>
                      <td className="rg-mono">{t.habitacion || "—"}</td>
                      <td>{t.nombre} {t.apellidos}</td>
                      <td>
                        {t.empadronado ? (
                          <span className="rg-badge rg-badge-ok">Sí</span>
                        ) : (
                          <span className="rg-badge rg-badge-neutral">No</span>
                        )}
                      </td>
                      <td className="rg-mono">{fmtMoney(t.renta)}</td>
                      <td>{fmtDate(end)}</td>
                      <td>
                        {overlapsThisMonth ? (
                          <span
                            className="rg-stamp"
                            style={{ color: paid ? "var(--ok)" : "var(--danger)" }}
                            onClick={() => onTogglePago(t.id, selectedMonth)}
                          >
                            {paid ? "Pagado" : "Pendiente"}
                          </span>
                        ) : (
                          <span style={{ color: "var(--text-dim)", fontSize: 12 }}>—</span>
                        )}
                      </td>
                      <td>
                        <div style={{ display: "flex", gap: 4 }}>
                          <button className="rg-icon-btn" onClick={() => onEdit(t)} title="Editar"><Pencil size={14} /></button>
                          <button
                            className="rg-icon-btn"
                            disabled={!telefonoWhatsApp(t.telefono)}
                            style={!telefonoWhatsApp(t.telefono) ? { opacity: .35, cursor: "not-allowed" } : undefined}
                            onClick={() => window.open(enlaceWhatsApp(t.telefono, rellenarMensajeWhatsApp("Hola {nombre}, ", t, selectedMonth).texto), "_blank", "noopener")}
                            title={telefonoWhatsApp(t.telefono) ? "Enviar WhatsApp" : "Teléfono no válido o vacío"}
                          ><MessageCircle size={14} /></button>
                          <button className="rg-icon-btn" onClick={() => onFree(t)} title="Liberar habitación"><DoorOpen size={14} /></button>
                          <button className="rg-icon-btn" onClick={() => onDelete(t)} title="Eliminar"><Trash2 size={14} /></button>
                        </div>
                      </td>
                    </tr>
                  );
                })}
              </tbody>
            </table>
          </div>
        )}
      </div>

      {showSobrantes && sobrantes.length > 0 && (
        <div className="rg-modal-overlay" onClick={() => setShowSobrantes(false)}>
          <div className="rg-modal" style={{ maxWidth: 640 }} onClick={(e) => e.stopPropagation()}>
            <div className="rg-modal-header">
              <div className="rg-modal-title">Fichas antiguas activas</div>
              <button className="rg-icon-btn" onClick={() => setShowSobrantes(false)} title="Cerrar"><X size={16} /></button>
            </div>
            <div style={{ fontSize: 13, color: "var(--text-dim)", marginBottom: 14, lineHeight: 1.5 }}>
              Estas fichas siguen marcadas como activas, pero la habitación que indican ya muestra a otro inquilino (o la etiqueta ya no existe).
              <br />• <strong style={{ color: "var(--text)" }}>Eliminar</strong> si es una copia de alguien que ya tiene su ficha buena en otra habitación. Sus pagos dejan de contar, así no se duplican los ingresos.
              <br />• <strong style={{ color: "var(--text)" }}>Pasar al histórico</strong> si de verdad fue un inquilino anterior de esa habitación. Sus pagos se conservan.
            </div>
            {sobrantes.map(t => {
              const fichaBuena = tenants.find(x => x.id !== t.id && x.activo && !idsSobrantes.has(x.id) &&
                String(x.nombre || "").trim().toLowerCase() === String(t.nombre || "").trim().toLowerCase() &&
                String(x.apellidos || "").trim().toLowerCase() === String(t.apellidos || "").trim().toLowerCase());
              const ocupante = tenants.find(x => x.activo && !idsSobrantes.has(x.id) && matchesRoom(x.habitacion, t.habitacion));
              const numPagos = Object.values(t.pagos || {}).filter(Boolean).length;
              return (
                <div key={t.id} style={{ borderTop: "1px solid var(--border)", padding: "12px 0" }}>
                  <div style={{ fontWeight: 600 }}>
                    <span className="rg-mono" style={{ color: "var(--text-dim)", marginRight: 8 }}>{t.habitacion || "—"}</span>
                    {t.nombre} {t.apellidos}
                  </div>
                  <div style={{ fontSize: 12.5, color: "var(--text-dim)", marginTop: 3 }}>
                    {ocupante ? `En Habitaciones, la ${t.habitacion} la ocupa ${ocupante.nombre} ${ocupante.apellidos || ""}.` : `La habitación "${t.habitacion || "—"}" no existe en Habitaciones.`}
                    {" "}{numPagos} pago(s) marcado(s) · inicio {fmtDate(t.fechaInicio)}
                  </div>
                  {fichaBuena && (
                    <div style={{ fontSize: 12.5, color: "var(--ok)", marginTop: 3 }}>
                      Ya tiene su ficha activa en la habitación {fichaBuena.habitacion}: probablemente es una copia.
                    </div>
                  )}
                  <div style={{ display: "flex", gap: 8, marginTop: 8, flexWrap: "wrap" }}>
                    <button className="rg-btn rg-btn-ghost" onClick={() => onEdit(t)}><Pencil size={13} /> Ver ficha</button>
                    <button className="rg-btn rg-btn-ghost" onClick={() => onArchivarSobrante(t)}><History size={13} /> Pasar al histórico</button>
                    <button className="rg-btn rg-btn-danger" onClick={() => onDelete(t)}><Trash2 size={13} /> Eliminar</button>
                  </div>
                </div>
              );
            })}
          </div>
        </div>
      )}

      {showWhatsApp && (
        <WhatsAppTodosModal
          tenants={sorted} selectedMonth={selectedMonth} monthLabel={monthLabel}
          onClose={() => setShowWhatsApp(false)}
        />
      )}
    </>
  );
}

/* Envío en cadena: un mensaje común (con variables) y la lista de inquilinos, cada uno con su
   botón "Enviar". Al pulsarlo se abre WhatsApp y la fila queda marcada como enviada. */
function WhatsAppTodosModal({ tenants, selectedMonth, monthLabel, onClose }) {
  const [plantilla, setPlantilla] = useState(PLANTILLAS_WHATSAPP[0].texto);
  const [dia, setDia] = useState(5);
  const [soloPendientes, setSoloPendientes] = useState(true);
  const [enviados, setEnviados] = useState({});
  const textareaRef = useRef(null);
  const mesCorto = monthLabel.split(" ")[0].toLowerCase();

  const filas = tenants
    .filter(t => !soloPendientes || (overlapsMonth(t, selectedMonth) && !(t.pagos && t.pagos[selectedMonth])))
    .map(t => {
      const { texto, faltan } = rellenarMensajeWhatsApp(plantilla, t, selectedMonth, dia);
      return { t, texto, faltan, url: enlaceWhatsApp(t.telefono, texto) };
    });
  const total = filas.filter(f => f.url).length;
  const hechos = filas.filter(f => f.url && enviados[f.t.id]).length;

  function elegirPlantilla(p) {
    setPlantilla(p.texto);
    setSoloPendientes(p.id === "pago");
    setEnviados({});
  }
  function insertarVariable(v) {
    const el = textareaRef.current;
    const marca = `{${v}}`;
    if (!el) { setPlantilla(p => p + marca); return; }
    const ini = el.selectionStart ?? plantilla.length;
    const fin = el.selectionEnd ?? plantilla.length;
    setPlantilla(plantilla.slice(0, ini) + marca + plantilla.slice(fin));
    requestAnimationFrame(() => { el.focus(); el.setSelectionRange(ini + marca.length, ini + marca.length); });
  }
  function enviar(f) {
    window.open(f.url, "_blank", "noopener");
    setEnviados(e => ({ ...e, [f.t.id]: true }));
  }

  return (
    <div className="rg-modal-overlay" onClick={onClose}>
      <div className="rg-modal" style={{ maxWidth: 620 }} onClick={(e) => e.stopPropagation()} role="dialog" aria-label="Enviar WhatsApp a todos">
        <div className="rg-modal-header">
          <div className="rg-modal-title">Enviar WhatsApp a todos</div>
          <button className="rg-icon-btn" onClick={onClose} title="Cerrar"><X size={16} /></button>
        </div>
        <div style={{ fontSize: 13, color: "var(--text-dim)", marginBottom: 16 }}>
          Pulsa “Enviar” en cada inquilino, envía el mensaje en WhatsApp y vuelve aquí para el siguiente.
        </div>

        <div style={{ display: "flex", gap: 8, flexWrap: "wrap", marginBottom: 12 }}>
          {PLANTILLAS_WHATSAPP.map(p => (
            <button key={p.id} className="rg-btn rg-btn-ghost" onClick={() => elegirPlantilla(p)}>{p.titulo}</button>
          ))}
        </div>

        <div className="rg-field">
          <label className="rg-label">Mensaje</label>
          <textarea ref={textareaRef} className="rg-textarea" rows={4} style={{ width: "100%" }} value={plantilla} onChange={(e) => setPlantilla(e.target.value)} />
          <div style={{ display: "flex", gap: 6, alignItems: "center", flexWrap: "wrap", marginTop: 8 }}>
            <span style={{ fontSize: 12, color: "var(--text-dim)" }}>Insertar:</span>
            {["nombre", "importe", "mes", "dia"].map(v => (
              <button key={v} className="rg-badge rg-badge-neutral" style={{ border: "none", cursor: "pointer" }} onClick={() => insertarVariable(v)}>{`{${v}}`}</button>
            ))}
          </div>
        </div>

        <div style={{ display: "flex", gap: 18, alignItems: "flex-end", flexWrap: "wrap", marginBottom: 16 }}>
          <div className="rg-field" style={{ marginBottom: 0, width: 110 }}>
            <label className="rg-label">Día {"{dia}"}</label>
            <input className="rg-input" type="number" min={1} max={31} value={dia} onChange={(e) => setDia(e.target.value)} style={{ width: "100%" }} />
          </div>
          <label className="rg-check" style={{ marginBottom: 8 }}>
            <input type="checkbox" checked={soloPendientes} onChange={(e) => { setSoloPendientes(e.target.checked); setEnviados({}); }} />
            Solo quien tiene pendiente el pago de {mesCorto}
          </label>
        </div>

        <div style={{ display: "flex", justifyContent: "space-between", alignItems: "center", marginBottom: 6 }}>
          <strong>{hechos} de {total} enviados</strong>
          {hechos > 0 && <button className="rg-btn rg-btn-ghost" onClick={() => setEnviados({})}><RotateCcw size={13} /> Empezar de nuevo</button>}
        </div>

        {filas.length === 0 ? (
          <div className="rg-empty" style={{ padding: 20 }}>
            <Check size={26} />
            <div>{soloPendientes ? `Nadie tiene pendiente el pago de ${mesCorto}.` : "No hay inquilinos activos."}</div>
          </div>
        ) : filas.map(f => (
          <div key={f.t.id} style={{ display: "flex", alignItems: "center", gap: 12, padding: "12px 0", borderTop: "1px solid var(--border)" }}>
            <div style={{ flex: 1, minWidth: 0 }}>
              <div style={{ fontWeight: 600 }}>
                <span className="rg-mono" style={{ color: "var(--text-dim)", marginRight: 8 }}>{f.t.habitacion || "—"}</span>
                {f.t.nombre} {f.t.apellidos}
              </div>
              <div style={{ fontSize: 12.5, color: "var(--text-dim)", whiteSpace: "pre-wrap", marginTop: 3 }}>{f.texto}</div>
              {!f.url && <div style={{ fontSize: 12, color: "var(--danger)", marginTop: 3 }}>Teléfono no válido o vacío: revisa su ficha.</div>}
              {f.url && f.faltan.length > 0 && <div style={{ fontSize: 12, color: "var(--danger)", marginTop: 3 }}>Falta: {f.faltan.join(", ")}</div>}
            </div>
            {enviados[f.t.id] ? (
              <button className="rg-btn rg-btn-ghost" onClick={() => enviar(f)} title="Volver a abrir WhatsApp"><Check size={14} /> Enviado</button>
            ) : (
              <button className="rg-btn" disabled={!f.url} onClick={() => enviar(f)}><MessageCircle size={14} /> Enviar</button>
            )}
          </div>
        ))}

        <div style={{ textAlign: "right", marginTop: 18 }}>
          <button className="rg-btn rg-btn-ghost" onClick={onClose}>Cerrar</button>
        </div>
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Habitaciones                                                         */
/* ------------------------------------------------------------------ */

function HabitacionesView({ tenants, selectedMonth, onEdit, onFree, onAddForRoom }) {
  const rooms = ROOM_LABELS;
  const ocupadas = rooms.filter(label => tenants.some(t => t.activo && matchesRoom(t.habitacion, label))).length;
  const [calYear, setCalYear] = useState(Number(selectedMonth.split("-")[0]));

  return (
    <>
      <div className="rg-topbar">
        <div>
          <h1 className="rg-h1">Habitaciones</h1>
          <div className="rg-sub">{ocupadas} de {TOTAL_HABITACIONES} ocupadas ahora mismo</div>
        </div>
      </div>

      <div className="rg-rooms-grid">
        {rooms.map(label => {
          const tenant = tenants.find(t => t.activo && matchesRoom(t.habitacion, label));
          const paid = tenant && !!(tenant.pagos && tenant.pagos[selectedMonth]);

          if (!tenant) {
            return (
              <div className="rg-room-card rg-room-free" key={label}>
                <div className="rg-room-number">Hab. {label}</div>
                <span className="rg-badge rg-badge-neutral" style={{ marginBottom: 10 }}><DoorOpen size={11} /> Libre</span>
                <div style={{ fontSize: 12.5, color: "var(--text-dim)", marginBottom: 14 }}>Sin inquilino actualmente.</div>
                <button className="rg-btn" style={{ width: "100%", justifyContent: "center" }} onClick={() => onAddForRoom(label)}>
                  <Plus size={15} /> Añadir inquilino
                </button>
              </div>
            );
          }

          return (
            <div className="rg-room-card rg-room-occupied" key={label}>
              <div className="rg-room-number">Hab. {label}</div>
              <span className="rg-badge rg-badge-ok" style={{ marginBottom: 10 }}><DoorClosed size={11} /> Ocupada</span>
              <div style={{ fontWeight: 600, fontSize: 14, marginBottom: 2 }}>{tenant.nombre} {tenant.apellidos}</div>
              <div style={{ fontSize: 12, color: "var(--text-dim)", marginBottom: 10 }}>{fmtMoney(tenant.renta)}/mes · fin {fmtDate(effectiveEnd(tenant))}</div>
              <div style={{ marginBottom: 14 }}>
                <span className="rg-badge" style={{ background: paid ? "var(--ok-dim)" : "var(--danger-dim)", color: paid ? "var(--ok)" : "var(--danger)" }}>
                  {paid ? "Pago al día" : "Pago pendiente"}
                </span>
              </div>
              <div style={{ display: "flex", gap: 8 }}>
                <button className="rg-btn rg-btn-ghost" style={{ flex: 1, justifyContent: "center" }} onClick={() => onEdit(tenant)}>
                  <Pencil size={13} /> Ver ficha
                </button>
                <button className="rg-btn rg-btn-ghost" style={{ flex: 1, justifyContent: "center" }} onClick={() => onFree(tenant)}>
                  <DoorOpen size={13} /> Liberar
                </button>
              </div>
            </div>
          );
        })}
      </div>

      <div className="rg-section-title" style={{ marginTop: 28 }}>Información adicional</div>
      <div className="rg-card" style={{ padding: 20 }}>
        <div className="rg-topbar" style={{ marginBottom: 14 }}>
          <div>
            <div className="rg-chart-title" style={{ padding: 0 }}>Calendario anual de ocupación</div>
            <div className="rg-sub" style={{ marginTop: 2 }}>De un vistazo, en qué mes se va quedando libre cada habitación</div>
          </div>
          <YearPicker year={calYear} onChange={setCalYear} />
        </div>
        <div className="rg-table-wrap">
          <table className="rg-table rg-occupancy-table">
            <thead>
              <tr>
                <th>Hab.</th>
                {MESES_CORTOS.map(m => <th key={m} className="center">{m}</th>)}
              </tr>
            </thead>
            <tbody>
              {rooms.map(label => (
                <tr key={label}>
                  <td className="rg-mono">{label}</td>
                  {MESES_CORTOS.map((_, idx) => {
                    const { percent, segments, tooltip } = roomMonthOccupancy(tenants, label, calYear, idx + 1);
                    if (percent === null) {
                      return (
                        <td key={idx} title={tooltip}>
                          <div className="rg-occ-track rg-occ-na" />
                        </td>
                      );
                    }
                    return (
                      <td key={idx} title={tooltip}>
                        <div className="rg-occ-track">
                          {segments.map((sg, i) => (
                            <div
                              key={i}
                              className={`rg-occ-fill ${sg.ocupado ? "rg-occ-fill-ocupado" : "rg-occ-fill-libre"}`}
                              style={{ width: `${sg.width}%`, minWidth: 3 }}
                            />
                          ))}
                        </div>
                      </td>
                    );
                  })}
                </tr>
              ))}
            </tbody>
          </table>
        </div>
        <div style={{ display: "flex", alignItems: "center", gap: 18, marginTop: 12, fontSize: 11.5, color: "var(--text-dim)", flexWrap: "wrap" }}>
          <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
            <div className="rg-occ-track" style={{ width: 30, display: "inline-block" }}><div className="rg-occ-fill rg-occ-fill-ocupado" style={{ width: "100%" }} /></div>
            Ocupada
          </div>
          <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
            <div className="rg-occ-track" style={{ width: 30, display: "inline-block" }}><div className="rg-occ-fill rg-occ-fill-libre" style={{ width: "100%" }} /></div>
            Libre
          </div>
          <div style={{ display: "flex", alignItems: "center", gap: 8 }}>
            <div className="rg-occ-track rg-occ-na" style={{ width: 30, display: "inline-block" }} />
            Antes del inicio de la gestión
          </div>
          <span>· cada barra representa los días del mes en orden (del 1 al último) · pasa el cursor sobre un mes para ver las fechas exactas</span>
        </div>
      </div>
    </>
  );
}

/* ------------------------------------------------------------------ */
/* Bloque de conceptos itemizados (Reparaciones / Otros gastos)         */
/* ------------------------------------------------------------------ */

function ItemsBlock({ selectedMonth, field, label, conceptos, addLabel, items, factura, onAddItem, onUpdateItem, onRemoveItem, onUploadFactura, onDeleteFactura, onViewDoc }) {
  const fileRef = useRef(null);
  const subtotal = items.reduce((s, it) => s + (Number(it.importe) || 0), 0);

  return (
    <div className="rg-items-block">
      <div className="rg-items-block-header">
        <span>{label}</span>
        <span className="rg-mono" style={{ fontSize: 12.5, color: "var(--text-dim)" }}>{fmtMoney(subtotal)}</span>
      </div>

      {items.length === 0 ? (
        <div className="rg-items-empty">Sin conceptos registrados este mes.</div>
      ) : (
        items.map(item => (
          <div className="rg-item-row" key={item.id}>
            <select
              className="rg-select" value={item.concepto}
              onChange={(e) => onUpdateItem(field, item.id, { concepto: e.target.value })}
            >
              {conceptos.map(c => <option key={c} value={c}>{c}</option>)}
            </select>
            <input
              type="number" min="0" step="0.01" className="rg-input rg-item-amount" placeholder="0"
              value={item.importe}
              onChange={(e) => onUpdateItem(field, item.id, { importe: e.target.value === "" ? "" : Number(e.target.value) })}
            />
            <button type="button" className="rg-icon-btn" onClick={() => onRemoveItem(field, item.id)} title="Eliminar">
              <Trash2 size={13} />
            </button>
          </div>
        ))
      )}

      <div className="rg-items-actions">
        <button type="button" className="rg-btn-link" onClick={() => onAddItem(field, conceptos[0])}>
          <Plus size={12} /> {addLabel}
        </button>

        {onUploadFactura && (
          <>
            <input
              type="file" accept=".pdf,image/*"
              ref={fileRef}
              style={{ display: "none" }}
              onChange={(e) => { if (e.target.files[0]) onUploadFactura(selectedMonth, field, e.target.files[0]); e.target.value = ""; }}
            />
            {factura ? (
              <div className="rg-factura-row" style={{ marginTop: 0 }}>
                <button type="button" className="rg-chip" onClick={() => onViewDoc(factura.path)} title={factura.name}>
                  <FileText size={11} /> Ver factura
                </button>
                <button type="button" className="rg-icon-btn" onClick={() => onDeleteFactura(selectedMonth, field)} title="Quitar factura">
                  <Trash2 size={12} />
                </button>
              </div>
            ) : (
              <button type="button" className="rg-btn-link" onClick={() => fileRef.current?.click()}>
                <Paperclip size={11} /> Adjuntar factura
              </button>
            )}
          </>
        )}
      </div>
    </div>
  );
}

/* ------------------------------------------------------------------ */
/* Gastos                                                               */
/* ------------------------------------------------------------------ */

function GastosView({ selectedMonth, monthLabel, shiftMonth, expenses, updateExpenseField, updateExpenseItems, incomeForMonth, fixedExpensesForMonth, managementFeeForMonth, totalExpensesForMonth, netProfitForMonth, yearData, selYear, onUploadFactura, onDeleteFactura, onViewDoc, updateGestionConfig }) {
  const monthExpenses = expenses[selectedMonth] || {};
  const ingresos = incomeForMonth(selectedMonth);
  const gestion = managementFeeForMonth(selectedMonth);
  const fijos = fixedExpensesForMonth(selectedMonth);
  const total = totalExpensesForMonth(selectedMonth);
  const beneficio = netProfitForMonth(selectedMonth);
  const facturaRefs = useRef({});
  const gestionConfig = expenses._settings || { modo: "porcentaje", porcentaje: 15, fijo: 0 };

  function addItem(field, defaultConcepto) {
    const current = monthExpenses[field] || [];
    updateExpenseItems(selectedMonth, field, [...current, { id: uid(), concepto: defaultConcepto, importe: "" }]);
  }
  function updateItem(field, id, patch) {
    const current = monthExpenses[field] || [];
    updateExpenseItems(selectedMonth, field, current.map(it => (it.id === id ? { ...it, ...patch } : it)));
  }
  function removeItem(field, id) {
    const current = monthExpenses[field] || [];
    updateExpenseItems(selectedMonth, field, current.filter(it => it.id !== id));
  }

  return (
    <>
      <div className="rg-topbar">
        <div>
          <h1 className="rg-h1">Gastos</h1>
          <div className="rg-sub">Registro mensual de gastos y configuración de la gestión</div>
        </div>
        <MonthPicker monthLabel={monthLabel} shiftMonth={shiftMonth} />
      </div>

      <div className="rg-card" style={{ padding: 20, marginBottom: 18 }}>
        <div className="rg-section-title">Configuración de la gestión</div>
        <div className="rg-form-grid">
          <div className="rg-field">
            <label className="rg-label">Modelo de gestión</label>
            <select
              className="rg-select" value={gestionConfig.modo}
              onChange={(e) => updateGestionConfig({ modo: e.target.value })}
            >
              <option value="porcentaje">Porcentaje sobre rentas cobradas</option>
              <option value="fijo">Cantidad fija mensual</option>
            </select>
          </div>
          {gestionConfig.modo === "fijo" ? (
            <div className="rg-field">
              <label className="rg-label">Cantidad fija de gestión (€/mes)</label>
              <input
                type="number" min="0" step="0.01" className="rg-input"
                value={gestionConfig.fijo}
                onChange={(e) => updateGestionConfig({ fijo: e.target.value === "" ? "" : Number(e.target.value) })}
              />
            </div>
          ) : (
            <div className="rg-field">
              <label className="rg-label">Porcentaje de gestión (%)</label>
              <input
                type="number" min="0" max="100" step="0.5" className="rg-input"
                value={gestionConfig.porcentaje}
                onChange={(e) => updateGestionConfig({ porcentaje: e.target.value === "" ? "" : Number(e.target.value) })}
              />
            </div>
          )}
        </div>
        <div style={{ fontSize: 12, color: "var(--text-dim)" }}>
          Este ajuste se aplica a todos los meses. Acordado entre la propiedad y quien gestiona el alquiler.
        </div>
      </div>

      <div className="rg-card" style={{ padding: 20, marginBottom: 18 }}>
        <div className="rg-section-title">Gastos fijos de {monthLabel}</div>
        <div className="rg-form-grid">
          {GASTOS_FIJOS_KEYS.map(k => {
            const factura = monthExpenses.facturas?.[k];
            return (
              <div className="rg-field" key={k}>
                <label className="rg-label">{GASTOS_FIJOS_LABELS[k]} (€)</label>
                <input
                  type="number" min="0" step="0.01" className="rg-input"
                  value={monthExpenses[k] ?? ""}
                  onChange={(e) => updateExpenseField(selectedMonth, k, e.target.value === "" ? "" : Number(e.target.value))}
                  placeholder="0"
                />
                <input
                  type="file" accept=".pdf,image/*"
                  ref={(el) => { facturaRefs.current[k] = el; }}
                  style={{ display: "none" }}
                  onChange={(e) => { if (e.target.files[0]) onUploadFactura(selectedMonth, k, e.target.files[0]); e.target.value = ""; }}
                />
                {factura ? (
                  <div className="rg-factura-row">
                    <button type="button" className="rg-chip" onClick={() => onViewDoc(factura.path)} title={factura.name}>
                      <FileText size={11} /> Ver factura
                    </button>
                    <button type="button" className="rg-icon-btn" onClick={() => onDeleteFactura(selectedMonth, k)} title="Quitar factura">
                      <Trash2 size={12} />
                    </button>
                  </div>
                ) : (
                  <button type="button" className="rg-btn-link" onClick={() => facturaRefs.current[k]?.click()}>
                    <Paperclip size={11} /> Adjuntar factura
                  </button>
                )}
              </div>
            );
          })}
        </div>

        <div className="rg-section-title">Reparaciones</div>
        <ItemsBlock
          selectedMonth={selectedMonth} field="reparacionesItems" label="Conceptos de reparación"
          conceptos={REPARACIONES_CONCEPTOS} addLabel="Añadir reparación"
          items={monthExpenses.reparacionesItems || []} factura={monthExpenses.facturas?.reparacionesItems}
          onAddItem={addItem} onUpdateItem={updateItem} onRemoveItem={removeItem}
          onUploadFactura={onUploadFactura} onDeleteFactura={onDeleteFactura} onViewDoc={onViewDoc}
        />

        <div className="rg-section-title">Otros gastos</div>
        <ItemsBlock
          selectedMonth={selectedMonth} field="otrosItems" label="Otros conceptos"
          conceptos={OTROS_CONCEPTOS} addLabel="Añadir otro gasto"
          items={monthExpenses.otrosItems || []} factura={monthExpenses.facturas?.otrosItems}
          onAddItem={addItem} onUpdateItem={updateItem} onRemoveItem={removeItem}
          onUploadFactura={onUploadFactura} onDeleteFactura={onDeleteFactura} onViewDoc={onViewDoc}
        />

        <div className="rg-section-title">Resumen calculado</div>
        <div className="rg-grid-cards cols-3" style={{ marginBottom: 0 }}>
          <div className="rg-card rg-stat">
            <div className="rg-stat-label">Gastos totales (sin gestión)</div>
            <div className="rg-stat-value">{fmtMoney(fijos)}</div>
          </div>
          <div className="rg-card rg-stat">
            <div className="rg-stat-label">
              Gestión ({gestionConfig.modo === "fijo" ? "cantidad fija" : `${gestionConfig.porcentaje || 0}% s/ cobrado`})
            </div>
            <div className="rg-stat-value" style={{ color: "var(--accent)" }}>{fmtMoney(gestion)}</div>
          </div>
          <div className="rg-card rg-stat">
            <div className="rg-stat-label">Gastos totales</div>
            <div className="rg-stat-value" style={{ color: "var(--danger)" }}>{fmtMoney(total)}</div>
          </div>
        </div>
        <div style={{ marginTop: 12, fontSize: 12.5, color: "var(--text-dim)" }}>
          Ingresos cobrados este mes: <strong className="rg-mono" style={{ color: "var(--ok)" }}>{fmtMoney(ingresos)}</strong> · Beneficio neto: <strong className="rg-mono" style={{ color: beneficio >= 0 ? "var(--ok)" : "var(--danger)" }}>{fmtMoney(beneficio)}</strong>
        </div>
      </div>

      <div className="rg-card">
        <div style={{ padding: "16px 20px 4px 20px" }} className="rg-chart-title">Histórico {selYear}</div>
        <div className="rg-table-wrap">
          <table className="rg-table">
            <thead>
              <tr>
                <th>Mes</th>
                <th>Ingresos</th>
                <th>Gastos (sin gestión)</th>
                <th>Gestión</th>
                <th>Gastos totales</th>
                <th>Beneficio neto</th>
              </tr>
            </thead>
            <tbody>
              {MESES.map((m, idx) => {
                const ym = ymKey(selYear, idx + 1);
                const ing = incomeForMonth(ym);
                const fij = fixedExpensesForMonth(ym);
                const ges = managementFeeForMonth(ym);
                const tot = totalExpensesForMonth(ym);
                const ben = netProfitForMonth(ym);
                const isCurrent = ym === selectedMonth;
                return (
                  <tr key={ym} style={isCurrent ? { background: "var(--accent-dim)" } : undefined}>
                    <td>{m}</td>
                    <td className="rg-mono">{fmtMoney(ing)}</td>
                    <td className="rg-mono">{fmtMoney(fij)}</td>
                    <td className="rg-mono">{fmtMoney(ges)}</td>
                    <td className="rg-mono">{fmtMoney(tot)}</td>
                    <td className="rg-mono" style={{ color: ben >= 0 ? "var(--ok)" : "var(--danger)" }}>{fmtMoney(ben)}</td>
                  </tr>
                );
              })}
            </tbody>
          </table>
        </div>
      </div>
    </>
  );
}

/* ------------------------------------------------------------------ */
/* Alertas                                                              */
/* ------------------------------------------------------------------ */

function AlertGroup({ title, icon, color, items, renderItem, emptyText }) {
  return (
    <div className="rg-alert-group">
      <div className="rg-alert-group-header" style={{ color }}>{icon} {title} <span className="rg-mono" style={{ fontSize: 12, color: "var(--text-dim)" }}>({items.length})</span></div>
      {items.length === 0 ? (
        <div style={{ fontSize: 13, color: "var(--text-dim)", padding: "4px 2px 8px 2px" }}>{emptyText}</div>
      ) : (
        items.map(renderItem)
      )}
    </div>
  );
}

function AlertasView({ alerts, onSelectTenant }) {
  return (
    <>
      <div className="rg-topbar">
        <div>
          <h1 className="rg-h1">Alertas</h1>
          <div className="rg-sub">Impagos, contratos y fianzas que requieren atención</div>
        </div>
      </div>

      <AlertGroup
        title="Impagos del mes en curso" icon={<AlertTriangle size={17} />} color="var(--danger)"
        items={alerts.impagos} emptyText="No hay impagos pendientes este mes."
        renderItem={(t) => (
          <div className="rg-alert-item" key={t.id} onClick={() => onSelectTenant(t)}>
            <div>
              <div className="rg-alert-item-name">{t.nombre} {t.apellidos}</div>
              <div className="rg-alert-item-sub">Habitación {t.habitacion || "—"}</div>
            </div>
            <span className="rg-badge rg-badge-danger">{fmtMoney(t.renta)}</span>
          </div>
        )}
      />

      <AlertGroup
        title="Fin de contrato próximo (30 días)" icon={<AlertTriangle size={17} />} color="var(--warn)"
        items={alerts.finContrato} emptyText="No hay contratos venciendo en los próximos 30 días."
        renderItem={(t) => (
          <div className="rg-alert-item" key={t.id} onClick={() => onSelectTenant(t)}>
            <div>
              <div className="rg-alert-item-name">{t.nombre} {t.apellidos}</div>
              <div className="rg-alert-item-sub">Habitación {t.habitacion || "—"} · Termina el {fmtDate(effectiveEnd(t))}</div>
            </div>
            <span className="rg-badge rg-badge-warn">{t.diasRestantes === 0 ? "Hoy" : `${t.diasRestantes} días`}</span>
          </div>
        )}
      />

      <AlertGroup
        title="Fianza no cobrada" icon={<ShieldAlert size={17} />} color="var(--info)"
        items={alerts.fianzaNoCobrada} emptyText="Todas las fianzas de inquilinos activos están cobradas."
        renderItem={(t) => (
          <div className="rg-alert-item" key={t.id} onClick={() => onSelectTenant(t)}>
            <div>
              <div className="rg-alert-item-name">{t.nombre} {t.apellidos}</div>
              <div className="rg-alert-item-sub">Habitación {t.habitacion || "—"}</div>
            </div>
            <span className="rg-badge rg-badge-info">{fmtMoney(t.fianzaImporte)}</span>
          </div>
        )}
      />

      <AlertGroup
        title="Fianza no devuelta" icon={<ShieldCheck size={17} />} color="var(--accent)"
        items={alerts.fianzaNoDevuelta} emptyText="No hay fianzas pendientes de devolución."
        renderItem={(t) => (
          <div className="rg-alert-item" key={t.id} onClick={() => onSelectTenant(t)}>
            <div>
              <div className="rg-alert-item-name">{t.nombre} {t.apellidos}</div>
              <div className="rg-alert-item-sub">Habitación {t.habitacion || "—"} · Contrato finalizado el {fmtDate(effectiveEnd(t))}</div>
            </div>
            <span className="rg-badge" style={{ background: "var(--accent-dim)", color: "var(--accent)" }}>{fmtMoney(t.fianzaImporte)}</span>
          </div>
        )}
      />

      <AlertGroup
        title="Sangonera la Seca — pagos pendientes (a partir del día 5)" icon={<Building2 size={17} />} color="var(--danger)"
        items={alerts.segundaPagosPendientes} emptyText="Sin pagos pendientes de marcar este mes en Sangonera la Seca."
        renderItem={(item, i) => (
          <div className="rg-alert-item" key={item.concepto}>
            <div>
              <div className="rg-alert-item-name">{item.concepto} sin cobrar</div>
              <div className="rg-alert-item-sub">Sangonera la Seca · Ya ha pasado el día 5 del mes</div>
            </div>
            <span className="rg-badge rg-badge-danger">{item.importe ? fmtMoney(item.importe) : "Sin importe"}</span>
          </div>
        )}
      />
    </>
  );
}

/* ------------------------------------------------------------------ */
/* Histórico de inquilinos                                              */
/* ------------------------------------------------------------------ */

/* ------------------------------------------------------------------ */
/* Gestión de incidencias                                               */
/* ------------------------------------------------------------------ */

function badgeClaseEstado(estado) {
  if (estado === "cerrada") return "rg-badge-ok";
  if (estado === "en_curso") return "rg-badge-warn";
  return "rg-badge-danger";
}

function IncidenciasView({ incidencias, ubicaciones, onAdd, onUpdate, onDelete, onUploadPresupuesto, onEliminarPresupuesto, onViewDoc }) {
  const [filtro, setFiltro] = useState("todas");
  const [showForm, setShowForm] = useState(false);
  const [confirmDelete, setConfirmDelete] = useState(null);

  const visibles = incidencias.filter(i => filtro === "todas" ? true : i.estado === filtro);
  const contadores = {
    todas: incidencias.length,
    abierta: incidencias.filter(i => i.estado === "abierta").length,
    en_curso: incidencias.filter(i => i.estado === "en_curso").length,
    cerrada: incidencias.filter(i => i.estado === "cerrada").length,
  };

  return (
    <>
      <div className="rg-topbar">
        <div>
          <h1 className="rg-h1">Incidencias</h1>
          <div className="rg-sub">Averías y reparaciones, con su estado y presupuesto</div>
        </div>
        <button className="rg-btn" onClick={() => setShowForm(true)}>
          <Plus size={14} /> Nueva incidencia
        </button>
      </div>

      <div style={{ display: "flex", gap: 8, marginBottom: 18, flexWrap: "wrap" }}>
        {[
          { key: "todas", label: "Todas" },
          { key: "abierta", label: "Abiertas" },
          { key: "en_curso", label: "En curso" },
          { key: "cerrada", label: "Cerradas" },
        ].map(f => (
          <button
            key={f.key}
            className="rg-btn rg-btn-ghost"
            style={filtro === f.key ? { borderColor: "var(--accent)", color: "var(--accent)" } : undefined}
            onClick={() => setFiltro(f.key)}
          >
            {f.label} ({contadores[f.key]})
          </button>
        ))}
      </div>

      {visibles.length === 0 ? (
        <div className="rg-card" style={{ padding: 24, textAlign: "center" }}>
          <Wrench size={26} style={{ color: "var(--text-dim)", marginBottom: 8 }} />
          <div style={{ fontWeight: 600, marginBottom: 4 }}>
            {incidencias.length === 0 ? "Todavía no has registrado ninguna incidencia" : "No hay incidencias con este filtro"}
          </div>
          <div style={{ fontSize: 12.5, color: "var(--text-dim)" }}>
            Registra aquí averías, reparaciones pendientes o cualquier aviso de una habitación o de Sangonera la Seca.
          </div>
        </div>
      ) : (
        <div style={{ display: "flex", flexDirection: "column", gap: 10 }}>
          {visibles.map(inc => (
            <IncidenciaCard
              key={inc.id} incidencia={inc}
              onUpdate={onUpdate} onDelete={() => setConfirmDelete(inc)}
              onUploadPresupuesto={onUploadPresupuesto} onEliminarPresupuesto={onEliminarPresupuesto}
              onViewDoc={onViewDoc}
            />
          ))}
        </div>
      )}

      {showForm && (
        <IncidenciaFormModal ubicaciones={ubicaciones} onSave={onAdd} onClose={() => setShowForm(false)} />
      )}

      {confirmDelete && (
        <div className="rg-modal-overlay" onClick={() => setConfirmDelete(null)}>
          <div className="rg-modal" style={{ maxWidth: 420 }} onClick={(e) => e.stopPropagation()}>
            <div className="rg-modal-title" style={{ marginBottom: 10 }}>¿Eliminar esta incidencia?</div>
            <p style={{ color: "var(--text-dim)", fontSize: 13.5, marginBottom: 18 }}>
              Se eliminará <strong style={{ color: "var(--text)" }}>"{confirmDelete.titulo}"</strong> y su presupuesto adjunto, si lo tiene. Esta acción no se puede deshacer.
            </p>
            <div style={{ display: "flex", gap: 10, justifyContent: "flex-end" }}>
              <button className="rg-btn rg-btn-ghost" onClick={() => setConfirmDelete(null)}>Cancelar</button>
              <button className="rg-btn rg-btn-danger" onClick={() => { onDelete(confirmDelete.id); setConfirmDelete(null); }}>Eliminar</button>
            </div>
          </div>
        </div>
      )}
    </>
  );
}

function IncidenciaCard({ incidencia, onUpdate, onDelete, onUploadPresupuesto, onEliminarPresupuesto, onViewDoc }) {
  const fileInputRef = useRef(null);
  const estadoInfo = INCIDENCIA_ESTADOS.find(e => e.value === incidencia.estado) || INCIDENCIA_ESTADOS[0];

  return (
    <div className="rg-card" style={{ padding: 16 }}>
      <div style={{ display: "flex", justifyContent: "space-between", alignItems: "flex-start", gap: 10, marginBottom: 8 }}>
        <div style={{ flex: 1 }}>
          <div style={{ display: "flex", alignItems: "center", gap: 8, marginBottom: 3, flexWrap: "wrap" }}>
            <span style={{ fontWeight: 700, fontSize: 14.5 }}>{incidencia.titulo || "Sin título"}</span>
            <span className={`rg-badge ${badgeClaseEstado(incidencia.estado)}`}>{estadoInfo.label}</span>
          </div>
          <div style={{ fontSize: 12, color: "var(--text-dim)" }}>
            {incidencia.habitacion && <>{incidencia.habitacion} · </>}
            {incidencia.categoria && <>{incidencia.categoria} · </>}
            Abierta el {fmtDate(incidencia.fechaCreacion)}
            {incidencia.estado === "cerrada" && incidencia.fechaCierre && <> · Cerrada el {fmtDate(incidencia.fechaCierre)}</>}
          </div>
        </div>
        <button className="rg-icon-btn" onClick={onDelete} title="Eliminar" style={{ color: "var(--danger)" }}>
          <Trash2 size={14} />
        </button>
      </div>

      {incidencia.descripcion && (
        <div style={{ fontSize: 13, color: "var(--text)", marginBottom: 12, whiteSpace: "pre-wrap" }}>{incidencia.descripcion}</div>
      )}

      <div style={{ display: "flex", flexWrap: "wrap", gap: 10, alignItems: "center" }}>
        <div className="rg-field" style={{ marginBottom: 0, minWidth: 160 }}>
          <select
            className="rg-select" value={incidencia.estado}
            onChange={(e) => onUpdate(incidencia.id, { estado: e.target.value })}
          >
            {INCIDENCIA_ESTADOS.map(e => <option key={e.value} value={e.value}>{e.label}</option>)}
          </select>
        </div>

        {incidencia.presupuestoImporte && (
          <span className="rg-badge rg-badge-neutral">Presupuesto: {fmtMoney(incidencia.presupuestoImporte)}</span>
        )}

        {incidencia.presupuestoDoc ? (
          <div className="rg-factura-row">
            <span className="rg-chip" style={{ cursor: "pointer" }} onClick={() => onViewDoc(incidencia.presupuestoDoc.path)}>
              <FileText size={11} /> {incidencia.presupuestoDoc.name}
            </span>
            <button className="rg-icon-btn" onClick={() => onEliminarPresupuesto(incidencia.id)} title="Quitar documento">
              <Trash2 size={12} />
            </button>
          </div>
        ) : (
          <>
            <button className="rg-btn rg-btn-ghost" style={{ fontSize: 12, padding: "6px 12px" }} onClick={() => fileInputRef.current?.click()}>
              <Upload size={12} /> Adjuntar presupuesto
            </button>
            <input
              ref={fileInputRef} type="file" style={{ display: "none" }}
              onChange={(e) => { if (e.target.files[0]) onUploadPresupuesto(incidencia.id, e.target.files[0]); e.target.value = ""; }}
            />
          </>
        )}
      </div>
    </div>
  );
}

function IncidenciaFormModal({ ubicaciones, onSave, onClose }) {
  const [titulo, setTitulo] = useState("");
  const [descripcion, setDescripcion] = useState("");
  const [habitacion, setHabitacion] = useState("");
  const [categoria, setCategoria] = useState("");
  const [presupuestoImporte, setPresupuestoImporte] = useState("");
  const [error, setError] = useState("");

  function handleGuardar() {
    if (!titulo.trim()) { setError("Escribe un título breve para la incidencia."); return; }
    onSave({ titulo: titulo.trim(), descripcion: descripcion.trim(), habitacion, categoria, presupuestoImporte });
    onClose();
  }

  return (
    <div className="rg-modal-overlay" onClick={onClose}>
      <div className="rg-modal" style={{ maxWidth: 520 }} onClick={(e) => e.stopPropagation()}>
        <div className="rg-modal-title" style={{ marginBottom: 16 }}>Nueva incidencia</div>

        <div className="rg-field">
          <label className="rg-label">Título</label>
          <input className="rg-input" value={titulo} onChange={(e) => setTitulo(e.target.value)} placeholder="Ej. Grifo de la cocina gotea" autoFocus />
        </div>

        <div className="rg-form-grid">
          <div className="rg-field">
            <label className="rg-label">Habitación o zona común (opcional)</label>
            <select className="rg-select" value={habitacion} onChange={(e) => setHabitacion(e.target.value)}>
              <option value="">Sin especificar</option>
              {ubicaciones.map(r => <option key={r} value={r}>{r}</option>)}
            </select>
          </div>
          <div className="rg-field">
            <label className="rg-label">Categoría (opcional)</label>
            <select className="rg-select" value={categoria} onChange={(e) => setCategoria(e.target.value)}>
              <option value="">Sin categoría</option>
              {REPARACIONES_CONCEPTOS.map(c => <option key={c} value={c}>{c}</option>)}
            </select>
          </div>
        </div>

        <div className="rg-field">
          <label className="rg-label">Descripción (opcional)</label>
          <textarea
            className="rg-input" rows={3} value={descripcion} onChange={(e) => setDescripcion(e.target.value)}
            placeholder="Detalles de la avería o la reparación..." style={{ resize: "vertical" }}
          />
        </div>

        <div className="rg-field">
          <label className="rg-label">Presupuesto estimado en € (opcional)</label>
          <input
            type="number" min="0" step="0.01" className="rg-input" value={presupuestoImporte}
            onChange={(e) => setPresupuestoImporte(e.target.value === "" ? "" : Number(e.target.value))}
            placeholder="0,00"
          />
        </div>

        {error && (
          <div style={{ background: "var(--danger-dim)", color: "var(--danger)", borderRadius: 8, padding: "9px 12px", fontSize: 12.5, marginBottom: 14 }}>{error}</div>
        )}

        <div style={{ display: "flex", gap: 10, justifyContent: "flex-end", marginTop: 6 }}>
          <button className="rg-btn rg-btn-ghost" onClick={onClose}>Cancelar</button>
          <button className="rg-btn" onClick={handleGuardar}>Guardar incidencia</button>
        </div>
      </div>
    </div>
  );
}

function HistoricoView({ tenants, onEdit, onExport, onReactivate, onDelete, onFianzaDevuelta, onFianzaRetenida, onFianzaDeshacer }) {
  const historicos = tenants
    .filter(t => !t.activo)
    .sort((a, b) => {
      const da = toDate(effectiveEnd(a)) || toDate(a.fechaInicio) || new Date(0);
      const db = toDate(effectiveEnd(b)) || toDate(b.fechaInicio) || new Date(0);
      return db - da; // más recientes primero
    });

  return (
    <>
      <div className="rg-topbar">
        <div>
          <h1 className="rg-h1">Histórico de inquilinos</h1>
          <div className="rg-sub">{historicos.length} contrato(s) finalizado(s)</div>
        </div>
        <button className="rg-btn rg-btn-ghost" onClick={onExport}><Download size={14} /> Exportar histórico</button>
      </div>

      <div className="rg-card">
        {historicos.length === 0 ? (
          <div className="rg-empty">
            <History size={30} />
            <div>Todavía no hay inquilinos en el histórico.</div>
            <div style={{ fontSize: 12, marginTop: 4 }}>
              Cuando liberes una habitación desde la sección Habitaciones, ese inquilino aparecerá aquí.
            </div>
          </div>
        ) : (
          <div className="rg-table-wrap">
            <table className="rg-table">
              <thead>
                <tr>
                  <th>Hab.</th>
                  <th>Inquilino</th>
                  <th>Contacto</th>
                  <th>Contrato</th>
                  <th>Prórroga</th>
                  <th>Renta pagada</th>
                  <th>Empadronado</th>
                  <th>Fianza</th>
                  <th></th>
                </tr>
              </thead>
              <tbody>
                {historicos.map(t => (
                  <tr key={t.id}>
                    <td className="rg-mono">{t.habitacion || "—"}</td>
                    <td>{t.nombre} {t.apellidos}</td>
                    <td style={{ fontSize: 12, lineHeight: 1.35 }}>
                      {t.telefono || t.correo ? (<>{t.telefono && <div>{t.telefono}</div>}{t.correo && <div style={{ color: "var(--text-dim)" }}>{t.correo}</div>}</>) : "—"}
                    </td>
                    <td style={{ fontSize: 12.5, lineHeight: 1.35 }}>
                      <div>{fmtDate(t.fechaInicio)}</div>
                      <div style={{ color: "var(--text-dim)" }}>→ {fmtDate(effectiveEnd(t))}</div>
                    </td>
                    <td>
                      {t.renovado ? (
                        <span className="rg-badge rg-badge-info">Sí, hasta {fmtDate(t.nuevaFechaFin)}</span>
                      ) : (
                        <span className="rg-badge rg-badge-neutral">No</span>
                      )}
                    </td>
                    <td className="rg-mono">{fmtMoney(t.renta)}</td>
                    <td>
                      {t.empadronado ? (
                        <span className="rg-badge rg-badge-ok">Sí</span>
                      ) : (
                        <span className="rg-badge rg-badge-neutral">No</span>
                      )}
                    </td>
                    <td>
                      {t.fianzaRetenida ? (
                        <div className="rg-fianza-celda">
                          <span className="rg-badge rg-badge-ok" title={t.fechaRetencionFianza ? `Retenida el ${fmtDate(t.fechaRetencionFianza)}` : undefined}>Me la quedé · {fmtMoney(t.fianzaImporte)}</span>
                          <button className="rg-link-btn" onClick={() => onFianzaDeshacer(t)} title="Volver a pendiente de devolver">Deshacer</button>
                        </div>
                      ) : t.fechaDevolucionFianza ? (
                        <span className="rg-badge rg-badge-neutral" title={`Devuelta el ${fmtDate(t.fechaDevolucionFianza)}`}>Devuelta · {fmtDate(t.fechaDevolucionFianza)}</span>
                      ) : t.fianzaImporte > 0 ? (
                        <div className="rg-fianza-celda">
                          <span className="rg-badge rg-badge-warn">Pendiente · {fmtMoney(t.fianzaImporte)}</span>
                          <div style={{ display: "flex", gap: 4 }}>
                            <button className="rg-btn rg-btn-ghost rg-btn-mini" onClick={() => onFianzaDevuelta(t)} title="Marcar como devuelta hoy">La devolví</button>
                            <button className="rg-btn rg-btn-ghost rg-btn-mini" onClick={() => onFianzaRetenida(t)} title="Renunció a ella: te la quedas">Me la quedé</button>
                          </div>
                        </div>
                      ) : (
                        "—"
                      )}
                    </td>
                    <td>
                      <div style={{ display: "flex", gap: 4 }}>
                        <button className="rg-icon-btn" onClick={() => onEdit(t)} title="Ver / editar"><Pencil size={14} /></button>
                        <button className="rg-icon-btn" onClick={() => onReactivate(t)} title="Reactivar (volver a inquilinos activos)"><RotateCcw size={14} /></button>
                        <button className="rg-icon-btn" onClick={() => onDelete(t)} title="Eliminar definitivamente" style={{ color: "var(--danger)" }}><Trash2 size={14} /></button>
                      </div>
                    </td>
                  </tr>
                ))}
              </tbody>
            </table>
          </div>
        )}
      </div>
    </>
  );
}

/* ------------------------------------------------------------------ */
/* Segunda vivienda (Sangonera la Seca)                                 */
/* ------------------------------------------------------------------ */

/* Campo de fecha con botón de borrado explícito: evita el problema de los inputs
   de fecha nativos en móvil, que a veces muestran hoy en gris y no dejan vaciarse. */
function DateClearField({ label, value, onChange, showStatus, paidLabel = "Pagado" }) {
  return (
    <div className="rg-field">
      <label className="rg-label">{label}</label>
      <div className="rg-date-clear-wrap">
        <input
          className="rg-input" type="date" value={value || ""}
          onChange={(e) => onChange(e.target.value)}
        />
        {!!value && (
          <button
            type="button" className="rg-date-clear-btn"
            onClick={() => onChange("")} title="Borrar fecha" aria-label="Borrar fecha"
          >
            <X size={13} />
          </button>
        )}
      </div>
      {showStatus && (
        <div className={`rg-pago-status ${value ? "is-paid" : "is-pending"}`}>
          {value ? `${paidLabel} el ${fmtDate(value)}` : "Sin marcar todavía"}
        </div>
      )}
    </div>
  );
}

function SegundaViviendaView({ segunda, selectedMonth, monthLabel, shiftMonth, selYear, onUpdateDatos, onUpdateMes, onUpdateItems }) {
  const datos = segunda.datos || {};
  const mes = segundaMesData(segunda, selectedMonth);

  const ingresosMes = segundaIngresosForMonth(segunda, selectedMonth);
  const gastosMes = segundaGastosForMonth(segunda, selectedMonth);
  const beneficioMes = segundaBeneficioForMonth(segunda, selectedMonth);
  const ingresosAcum = segundaAcumuladoAnual(segunda, selYear, segundaIngresosForMonth);
  const gastosAcum = segundaAcumuladoAnual(segunda, selYear, segundaGastosForMonth);
  const beneficioAcum = ingresosAcum - gastosAcum;

  // Desde el inicio real del contrato (2024), no solo del año en curso.
  const ingresosTotal = segundaAcumuladoTotal(segunda, segundaIngresosForMonth);
  const gastosTotal = segundaAcumuladoTotal(segunda, segundaGastosForMonth);
  const beneficioTotal = ingresosTotal - gastosTotal;

  function addItem(field, defaultConcepto) {
    const current = mes[field] || [];
    onUpdateItems(selectedMonth, field, [...current, { id: uid(), concepto: defaultConcepto, importe: "" }]);
  }
  function updateItem(field, id, patch) {
    const current = mes[field] || [];
    onUpdateItems(selectedMonth, field, current.map(it => (it.id === id ? { ...it, ...patch } : it)));
  }
  function removeItem(field, id) {
    const current = mes[field] || [];
    onUpdateItems(selectedMonth, field, current.filter(it => it.id !== id));
  }

  return (
    <>
      <div className="rg-topbar">
        <div>
          <h1 className="rg-h1">Sangonera la Seca</h1>
          <div className="rg-sub">Vivienda de larga estancia (contrato de 5 años) · independiente de las habitaciones</div>
        </div>
        <MonthPicker monthLabel={monthLabel} shiftMonth={shiftMonth} />
      </div>

      <div className="rg-card" style={{ padding: 20, marginBottom: 18 }}>
        <div className="rg-section-title">Datos del inquilino y del contrato</div>
        <div className="rg-form-grid">
          <div className="rg-field">
            <label className="rg-label">Nombre y apellidos</label>
            <input className="rg-input" value={datos.nombre || ""} onChange={(e) => onUpdateDatos({ nombre: e.target.value })} placeholder="Nombre completo" />
          </div>
          <div className="rg-field">
            <label className="rg-label">Teléfono</label>
            <input className="rg-input" value={datos.telefono || ""} onChange={(e) => onUpdateDatos({ telefono: e.target.value })} placeholder="600 000 000" />
          </div>
          <div className="rg-field">
            <label className="rg-label">Correo electrónico</label>
            <input className="rg-input" type="email" value={datos.correo || ""} onChange={(e) => onUpdateDatos({ correo: e.target.value })} placeholder="correo@ejemplo.com" />
          </div>
          <div />
          <DateClearField label="Fecha de inicio de contrato" value={datos.fechaInicio} onChange={(v) => onUpdateDatos({ fechaInicio: v })} />
          <DateClearField label="Fecha de fin de contrato" value={datos.fechaFinContrato} onChange={(v) => onUpdateDatos({ fechaFinContrato: v })} />
        </div>
      </div>

      <div className="rg-card" style={{ padding: 20, marginBottom: 18 }}>
        <div className="rg-section-title">Registro de pagos de {monthLabel}</div>
        <div style={{ fontSize: 11.5, color: "var(--text-dim)", marginTop: -6, marginBottom: 12 }}>
          La renta cambia con el tiempo según lo pactado — introdúcela cada mes, no se rellena sola.
        </div>
        <div className="rg-form-grid">
          <div className="rg-field">
            <label className="rg-label">Renta de este mes (€)</label>
            <input className="rg-input" type="number" min="0" step="0.01" value={mes.renta ?? ""} onChange={(e) => onUpdateMes(selectedMonth, { renta: e.target.value === "" ? "" : Number(e.target.value) })} placeholder="0" />
          </div>
          <DateClearField label="Fecha de pago de la renta" value={mes.fechaPagoRenta} onChange={(v) => onUpdateMes(selectedMonth, { fechaPagoRenta: v })} showStatus paidLabel="Cobrada" />
          <div className="rg-field">
            <label className="rg-label">Luz — importe (€)</label>
            <input className="rg-input" type="number" min="0" step="0.01" value={mes.luzImporte ?? ""} onChange={(e) => onUpdateMes(selectedMonth, { luzImporte: e.target.value === "" ? "" : Number(e.target.value) })} placeholder="0" />
          </div>
          <DateClearField label="Luz — fecha de pago" value={mes.fechaPagoLuz} onChange={(v) => onUpdateMes(selectedMonth, { fechaPagoLuz: v })} showStatus />
          <div className="rg-field">
            <label className="rg-label">Agua — importe (€)</label>
            <input className="rg-input" type="number" min="0" step="0.01" value={mes.aguaImporte ?? ""} onChange={(e) => onUpdateMes(selectedMonth, { aguaImporte: e.target.value === "" ? "" : Number(e.target.value) })} placeholder="0" />
          </div>
          <DateClearField label="Agua — fecha de pago" value={mes.fechaPagoAgua} onChange={(v) => onUpdateMes(selectedMonth, { fechaPagoAgua: v })} showStatus />
        </div>
        <div style={{ fontSize: 11.5, color: "var(--text-dim)", marginTop: -6, marginBottom: 4 }}>
          La luz y el agua corren a cargo de la inquilina — se registran aquí solo para llevar el control de sus importes y fechas de pago, no cuentan como gasto de la propiedad.
        </div>
      </div>

      <div className="rg-card" style={{ padding: 20, marginBottom: 18 }}>
        <div className="rg-section-title">Gastos a cargo de la propiedad — {monthLabel}</div>
        <div className="rg-form-grid">
          <div className="rg-field">
            <label className="rg-label">IBI — importe (€)</label>
            <input className="rg-input" type="number" min="0" step="0.01" value={mes.ibiImporte ?? ""} onChange={(e) => onUpdateMes(selectedMonth, { ibiImporte: e.target.value === "" ? "" : Number(e.target.value) })} placeholder="0" />
          </div>
          <DateClearField label="IBI — fecha de pago" value={mes.ibiFecha} onChange={(v) => onUpdateMes(selectedMonth, { ibiFecha: v })} showStatus paidLabel="Pagado" />
        </div>

        <ItemsBlock
          selectedMonth={selectedMonth} field="reparacionesItems" label="Conceptos de reparación"
          conceptos={REPARACIONES_CONCEPTOS} addLabel="Añadir reparación"
          items={mes.reparacionesItems || []}
          onAddItem={addItem} onUpdateItem={updateItem} onRemoveItem={removeItem}
        />
      </div>

      <div className="rg-card" style={{ padding: 20 }}>
        <div className="rg-section-title">Resumen económico de esta vivienda</div>
        <div className="rg-grid-cards cols-3">
          <div className="rg-card rg-stat">
            <div className="rg-stat-label">Ingresos del mes</div>
            <div className="rg-stat-value" style={{ color: "var(--ok)" }}>{fmtMoney(ingresosMes)}</div>
          </div>
          <div className="rg-card rg-stat">
            <div className="rg-stat-label">Gastos del mes</div>
            <div className="rg-stat-value" style={{ color: "var(--danger)" }}>{fmtMoney(gastosMes)}</div>
          </div>
          <div className="rg-card rg-stat">
            <div className="rg-stat-label">Beneficio del mes</div>
            <div className="rg-stat-value" style={{ color: beneficioMes >= 0 ? "var(--ok)" : "var(--danger)" }}>{fmtMoney(beneficioMes)}</div>
          </div>
        </div>
        <div className="rg-grid-cards cols-3" style={{ marginBottom: 0 }}>
          <div className="rg-card rg-stat">
            <div className="rg-stat-label">Ingresos acumulados {selYear}</div>
            <div className="rg-stat-value">{fmtMoney(ingresosAcum)}</div>
          </div>
          <div className="rg-card rg-stat">
            <div className="rg-stat-label">Gastos acumulados {selYear}</div>
            <div className="rg-stat-value">{fmtMoney(gastosAcum)}</div>
          </div>
          <div className="rg-card rg-stat">
            <div className="rg-stat-label">Beneficio acumulado {selYear}</div>
            <div className="rg-stat-value" style={{ color: beneficioAcum >= 0 ? "var(--ok)" : "var(--danger)" }}>{fmtMoney(beneficioAcum)}</div>
          </div>
        </div>

        <div className="rg-section-title" style={{ marginTop: 24 }}>Desde el inicio del contrato{datos.fechaInicio ? ` (${fmtDate(datos.fechaInicio)})` : ""}</div>
        <div className="rg-grid-cards cols-3" style={{ marginBottom: 0 }}>
          <div className="rg-card rg-stat">
            <div className="rg-stat-label">Ingresos totales acumulados</div>
            <div className="rg-stat-value">{fmtMoney(ingresosTotal)}</div>
          </div>
          <div className="rg-card rg-stat">
            <div className="rg-stat-label">Gastos totales (IBI + reparaciones)</div>
            <div className="rg-stat-value">{fmtMoney(gastosTotal)}</div>
          </div>
          <div className="rg-card rg-stat">
            <div className="rg-stat-label">Diferencia total acumulada</div>
            <div className="rg-stat-value" style={{ color: beneficioTotal >= 0 ? "var(--ok)" : "var(--danger)" }}>{fmtMoney(beneficioTotal)}</div>
          </div>
        </div>
        <div style={{ fontSize: 11.5, color: "var(--text-dim)", marginTop: 8 }}>
          Los suministros (luz y agua) no se incluyen aquí porque los paga la inquilina directamente.
        </div>
      </div>
    </>
  );
}

/* ------------------------------------------------------------------ */
/* Formulario de inquilino (modal)                                      */
/* ------------------------------------------------------------------ */

function TenantFormModal({ tenant, onCancel, onSave, notify, onViewDoc, selectedMonth, onGenerarRecibo, tenants }) {
  const [form, setForm] = useState(() => {
    let historial = Array.isArray(tenant.historialRenta) ? [...tenant.historialRenta] : [];
    if (historial.length === 0) {
      // Inquilino ya existente antes de que existiera este historial: lo iniciamos con la
      // renta que tiene ahora mismo, vigente desde el inicio de su contrato. Si es un
      // inquilino totalmente nuevo (sin id todavía), esto también le da su primera entrada.
      const mesInicio = tenant.fechaInicio ? tenant.fechaInicio.slice(0, 7) : selectedMonth;
      historial = [{ desde: mesInicio, importe: Number(tenant.renta) || 0 }];
    }
    return { ...tenant, historialRenta: historial };
  });
  const [fianzaTouched, setFianzaTouched] = useState(!!tenant.fianzaImporte);
  const [uploadingContrato, setUploadingContrato] = useState(false);
  const [uploadingIdentidad, setUploadingIdentidad] = useState(false);
  const contratoInputRef = useRef(null);
  const identidadInputRef = useRef(null);
  const year = new Date().getFullYear();

  function set(field, value) {
    setForm(prev => ({ ...prev, [field]: value }));
  }
  function togglePago(ym) {
    setForm(prev => ({ ...prev, pagos: { ...(prev.pagos || {}), [ym]: !prev.pagos?.[ym] } }));
  }
  function handleGenerarRecibo(ym) {
    const numero = onGenerarRecibo ? onGenerarRecibo(tenant.id, ym) : null;
    const etiquetaVivienda = `Habitación ${form.habitacion} — Calle Azorín, 6 Bajo, 30820 Alcantarilla-Murcia`;
    generarReciboPDF(form, DATOS_ARRENDADOR_RECIBO, etiquetaVivienda, ym, numero);
  }
  function setRenta(value) {
    setForm(prev => {
      const importeNum = Number(value) || 0;
      const historialPrevio = Array.isArray(prev.historialRenta) ? prev.historialRenta : [];
      // El cambio rápido de renta se aplica desde el mes que se esté viendo ahora mismo en la
      // app en adelante — sin tocar ninguna entrada anterior, que conserva la renta que tenía.
      const historial = [
        ...historialPrevio.filter(e => e.desde !== selectedMonth),
        { desde: selectedMonth, importe: importeNum },
      ].sort((a, b) => a.desde.localeCompare(b.desde));
      return {
        ...prev,
        renta: value,
        historialRenta: historial,
        // Mientras la fianza no se haya editado a mano, sigue igualando una mensualidad
        fianzaImporte: fianzaTouched ? prev.fianzaImporte : value
      };
    });
  }
  function setFianza(value) {
    setFianzaTouched(true);
    set("fianzaImporte", value);
  }
  function updateHistorialEntry(idx, field, value) {
    setForm(prev => {
      const historial = [...prev.historialRenta];
      historial[idx] = { ...historial[idx], [field]: field === "importe" ? (Number(value) || 0) : value };
      return { ...prev, historialRenta: historial };
    });
  }
  function removeHistorialEntry(idx) {
    setForm(prev => ({ ...prev, historialRenta: prev.historialRenta.filter((_, i) => i !== idx) }));
  }
  function addHistorialEntry() {
    setForm(prev => ({
      ...prev,
      historialRenta: [...prev.historialRenta, { desde: selectedMonth, importe: Number(prev.renta) || 0 }]
        .sort((a, b) => a.desde.localeCompare(b.desde)),
    }));
  }

  const [generandoContrato, setGenerandoContrato] = useState(false);
  async function handleGenerarContrato() {
    const { obligatorios, opcionales } = validarContrato(form);
    if (obligatorios.length) {
      notify && notify(`Faltan datos para generar el contrato: ${obligatorios.join(", ")}.`);
      return;
    }
    if (opcionales.length) {
      const continuar = window.confirm(
        `Faltan estos datos de contacto del inquilino: ${opcionales.join(", ")}.\n\n` +
        `Pulsa "Aceptar" para generar el contrato igualmente, dejando esos datos en blanco para ` +
        `rellenarlos a mano más adelante — o "Cancelar" para completarlos ahora.`
      );
      if (!continuar) return;
    }
    setGenerandoContrato(true);
    try {
      const numCamas = calcularCamasHabitacion(tenants, form.habitacion);
      await generarContratoDocx(form, numCamas);
      notify && notify("Contrato generado. Revisa tu carpeta de descargas.");
    } catch (e) {
      console.error("Error al generar contrato", e);
      notify && notify(e.message || "No se pudo generar el contrato.");
    } finally {
      setGenerandoContrato(false);
    }
  }

  async function handleUploadDocs(kind, fileList) {
    const files = Array.from(fileList || []);
    if (!files.length) return;
    const field = kind === "contrato" ? "documentosContrato" : "documentosIdentidad";
    const setUploading = kind === "contrato" ? setUploadingContrato : setUploadingIdentidad;
    setUploading(true);
    try {
      const uploaded = [];
      for (const file of files) {
        const path = `tenants/${form.id}/${kind}/${Date.now()}_${sanitizeFileName(file.name)}`;
        const meta = await uploadDoc(path, file);
        uploaded.push(meta);
      }
      setForm(prev => ({ ...prev, [field]: [...(prev[field] || []), ...uploaded] }));
      notify && notify("Documento subido.");
    } catch (e) {
      console.error("Error al subir documento", e);
      notify && notify("No se pudo subir el documento. Comprueba tu conexión.");
    } finally {
      setUploading(false);
    }
  }

  async function handleDeleteDoc(kind, idx) {
    const field = kind === "contrato" ? "documentosContrato" : "documentosIdentidad";
    const doc = (form[field] || [])[idx];
    if (!doc) return;
    try {
      await deleteDoc(doc.path);
    } catch (e) {
      console.error("Error al borrar documento", e);
    }
    setForm(prev => ({ ...prev, [field]: (prev[field] || []).filter((_, i) => i !== idx) }));
  }

  return (
    <div className="rg-modal-overlay" onClick={onCancel}>
      <div className="rg-modal" onClick={(e) => e.stopPropagation()}>
        <div className="rg-modal-header">
          <div className="rg-modal-title">{tenant.nombre ? "Editar inquilino" : "Nuevo inquilino"}</div>
          <button className="rg-icon-btn" onClick={onCancel}><X size={18} /></button>
        </div>

        <div className="rg-section-title">Datos personales</div>
        <div className="rg-form-grid">
          <div className="rg-field">
            <label className="rg-label">Habitación</label>
            <input className="rg-input" value={form.habitacion} onChange={(e) => set("habitacion", e.target.value)} placeholder="Ej. 3" />
          </div>
          <div className="rg-field">
            <label className="rg-label">Nombre</label>
            <input className="rg-input" value={form.nombre} onChange={(e) => set("nombre", e.target.value)} />
          </div>
          <div className="rg-field">
            <label className="rg-label">Apellidos</label>
            <input className="rg-input" value={form.apellidos} onChange={(e) => set("apellidos", e.target.value)} />
          </div>
          <div className="rg-field">
            <label className="rg-label">Tipo de documento</label>
            <select className="rg-select" value={form.tipoDocumento} onChange={(e) => set("tipoDocumento", e.target.value)}>
              <option value="DNI">DNI</option>
              <option value="NIE">NIE</option>
              <option value="Pasaporte">Pasaporte</option>
            </select>
          </div>
          <div className="rg-field">
            <label className="rg-label">Número de documento</label>
            <input className="rg-input" value={form.numeroDocumento} onChange={(e) => set("numeroDocumento", e.target.value)} placeholder="Ej. 12345678A" />
          </div>
          <div className="rg-field">
            <label className="rg-label">Nacionalidad</label>
            <input className="rg-input" value={form.nacionalidad} onChange={(e) => set("nacionalidad", e.target.value)} />
          </div>
          <div className="rg-field">
            <label className="rg-label">Teléfono</label>
            <input className="rg-input" value={form.telefono} onChange={(e) => set("telefono", e.target.value)} />
          </div>
          <div className="rg-field">
            <label className="rg-label">Correo</label>
            <input className="rg-input" type="email" value={form.correo} onChange={(e) => set("correo", e.target.value)} />
          </div>
          <div className="rg-field">
            <label className="rg-check">
              <input type="checkbox" checked={!!form.empadronado} onChange={(e) => set("empadronado", e.target.checked)} />
              Empadronado
            </label>
          </div>
          <div className="rg-field">
            <label className="rg-check">
              <input type="checkbox" checked={!!form.activo} onChange={(e) => {
                const activo = e.target.checked;
                setForm(prev => ({ ...prev, activo, fechaSalida: activo ? "" : (prev.fechaSalida || todayISO()) }));
              }} />
              Habitación ocupada (activo)
            </label>
          </div>
          {!form.activo && (
            <DateField label="Fecha de salida (habitación liberada)" value={form.fechaSalida || ""} onChange={(v) => set("fechaSalida", v)} />
          )}
        </div>

        <div className="rg-section-title">Contrato y renta</div>
        <div className="rg-form-grid">
          <DateField label="Fecha inicio contrato" value={form.fechaInicio} onChange={(v) => set("fechaInicio", v)} />
          <DateField label="Fecha final contrato" value={form.fechaFin} onChange={(v) => set("fechaFin", v)} />
          <div className="rg-field">
            <label className="rg-check">
              <input type="checkbox" checked={!!form.renovado} onChange={(e) => set("renovado", e.target.checked)} />
              Contrato renovado
            </label>
          </div>
          {form.renovado && (
            <DateField label="Nueva fecha fin" value={form.nuevaFechaFin} onChange={(v) => set("nuevaFechaFin", v)} />
          )}
          <div className="rg-field">
            <label className="rg-label">Renta mensual (€)</label>
            <input className="rg-input" type="number" min="0" step="0.01" value={form.renta} onChange={(e) => setRenta(e.target.value === "" ? "" : Number(e.target.value))} />
            <div style={{ fontSize: 11, color: "var(--text-dim)", marginTop: 4 }}>
              Si cambias este importe, se aplicará desde el mes que tengas seleccionado en ese
              momento — los meses ya pasados conservan la renta que tenían entonces.
            </div>
          </div>
        </div>

        <div className="rg-section-title">Historial de renta</div>
        <div style={{ fontSize: 11.5, color: "var(--text-dim)", marginTop: -6, marginBottom: 10 }}>
          Si algún mes pasado no muestra la renta correcta, corrígelo aquí a mano.
        </div>
        <div style={{ display: "flex", flexDirection: "column", gap: 8, marginBottom: 16 }}>
          {form.historialRenta.map((entrada, idx) => (
            <div key={idx} style={{ display: "flex", gap: 8, alignItems: "center" }}>
              <input
                type="month" className="rg-input" style={{ maxWidth: 150 }}
                value={entrada.desde}
                onChange={(e) => updateHistorialEntry(idx, "desde", e.target.value)}
              />
              <span style={{ color: "var(--text-dim)", fontSize: 12 }}>desde →</span>
              <input
                type="number" min="0" step="0.01" className="rg-input" style={{ maxWidth: 110 }}
                value={entrada.importe}
                onChange={(e) => updateHistorialEntry(idx, "importe", e.target.value)}
              />
              <span style={{ color: "var(--text-dim)", fontSize: 12 }}>€/mes</span>
              {form.historialRenta.length > 1 && (
                <button type="button" className="rg-icon-btn" onClick={() => removeHistorialEntry(idx)} title="Quitar este periodo">
                  <Trash2 size={13} />
                </button>
              )}
            </div>
          ))}
          <button type="button" className="rg-btn rg-btn-ghost" style={{ alignSelf: "flex-start", fontSize: 12, padding: "6px 12px" }} onClick={addHistorialEntry}>
            <Plus size={12} /> Añadir periodo
          </button>
        </div>

        <div className="rg-section-title">Fianza</div>
        <div className="rg-form-grid">
          <div className="rg-field">
            <label className="rg-label">Importe fianza (€)</label>
            <input className="rg-input" type="number" min="0" step="0.01" value={form.fianzaImporte} onChange={(e) => setFianza(Number(e.target.value))} />
            <div style={{ fontSize: 11, color: "var(--text-dim)", marginTop: 4 }}>
              Por defecto, una mensualidad ({fmtMoney(form.renta)}). Puedes cambiarla libremente.
            </div>
          </div>
          <div />
          <DateField label="Fecha pago fianza" value={form.fechaPagoFianza} onChange={(v) => set("fechaPagoFianza", v)} />
          <DateField label="Fecha devolución fianza" value={form.fechaDevolucionFianza} onChange={(v) => set("fechaDevolucionFianza", v)} />
          <label className="rg-check" style={{ display: "flex", alignItems: "center", gap: 8, fontSize: 13.5, cursor: "pointer" }}>
            <input type="checkbox" checked={!!form.fianzaRetenida}
              onChange={(e) => setForm(prev => ({ ...prev, fianzaRetenida: e.target.checked, fechaRetencionFianza: e.target.checked ? (prev.fechaRetencionFianza || prev.fechaSalida || todayISO()) : "", fechaDevolucionFianza: e.target.checked ? "" : prev.fechaDevolucionFianza }))} />
            Fianza retenida: renunció a ella y me la quedo
          </label>
          {form.fianzaRetenida ? (
            <DateField label="Fecha en que se retuvo" value={form.fechaRetencionFianza} onChange={(v) => set("fechaRetencionFianza", v)} />
          ) : <div />}
        </div>

        <div className="rg-section-title">Documentos</div>

        <div className="rg-doc-block">
          <div className="rg-doc-block-header">
            <span>Contrato y prórrogas</span>
            <div style={{ display: "flex", gap: 8 }}>
              <button type="button" className="rg-btn rg-btn-ghost" onClick={handleGenerarContrato} disabled={generandoContrato}>
                <FileSignature size={13} /> {generandoContrato ? "Generando…" : "Generar contrato"}
              </button>
              <button type="button" className="rg-btn rg-btn-ghost" onClick={() => contratoInputRef.current?.click()} disabled={uploadingContrato}>
                <Upload size={13} /> {uploadingContrato ? "Subiendo…" : "Subir archivo"}
              </button>
            </div>
            <input
              ref={contratoInputRef} type="file" accept=".pdf,image/*" multiple style={{ display: "none" }}
              onChange={(e) => { handleUploadDocs("contrato", e.target.files); e.target.value = ""; }}
            />
          </div>
          <div style={{ fontSize: 11.5, color: "var(--text-dim)", marginTop: -4, marginBottom: 10 }}>
            Genera el contrato en Word con los datos de esta ficha, listo para revisar, imprimir y firmar. La fecha del contrato se calcula automáticamente 3 días antes del inicio del alquiler.
          </div>
          {(form.documentosContrato || []).length === 0 ? (
            <div className="rg-doc-empty">Sin documentos todavía. Sube aquí el contrato inicial y, más adelante, cada prórroga como archivo aparte.</div>
          ) : (
            <ul className="rg-doc-list">
              {form.documentosContrato.map((d, i) => (
                <li key={d.path}>
                  <FileText size={13} />
                  <span className="rg-doc-name" onClick={() => onViewDoc(d.path)} title="Abrir documento">{d.name}</span>
                  <span className="rg-doc-date">{fmtDate(d.uploadedAt.slice(0, 10))}</span>
                  <button type="button" className="rg-icon-btn" onClick={() => handleDeleteDoc("contrato", i)} title="Eliminar"><Trash2 size={12} /></button>
                </li>
              ))}
            </ul>
          )}
        </div>

        <div className="rg-doc-block">
          <div className="rg-doc-block-header">
            <span>Documento de identidad</span>
            <button type="button" className="rg-btn rg-btn-ghost" onClick={() => identidadInputRef.current?.click()} disabled={uploadingIdentidad}>
              <Upload size={13} /> {uploadingIdentidad ? "Subiendo…" : "Subir archivo"}
            </button>
            <input
              ref={identidadInputRef} type="file" accept=".pdf,image/*" multiple style={{ display: "none" }}
              onChange={(e) => { handleUploadDocs("identidad", e.target.files); e.target.value = ""; }}
            />
          </div>
          {(form.documentosIdentidad || []).length === 0 ? (
            <div className="rg-doc-empty">Sin documentos todavía. Sube aquí el DNI, NIE o pasaporte (anverso y reverso si hace falta).</div>
          ) : (
            <ul className="rg-doc-list">
              {form.documentosIdentidad.map((d, i) => (
                <li key={d.path}>
                  <FileText size={13} />
                  <span className="rg-doc-name" onClick={() => onViewDoc(d.path)} title="Abrir documento">{d.name}</span>
                  <span className="rg-doc-date">{fmtDate(d.uploadedAt.slice(0, 10))}</span>
                  <button type="button" className="rg-icon-btn" onClick={() => handleDeleteDoc("identidad", i)} title="Eliminar"><Trash2 size={12} /></button>
                </li>
              ))}
            </ul>
          )}
        </div>

        <div className="rg-section-title">Pagos {year} (clic para marcar pagado / pendiente)</div>
        <div className="rg-pago-grid">
          {MESES_CORTOS.map((m, idx) => {
            const ym = ymKey(year, idx + 1);
            const paid = !!form.pagos?.[ym];
            return (
              <div key={ym} className={`rg-pago-cell ${paid ? "paid" : "unpaid"}`} onClick={() => togglePago(ym)}>
                {m}
              </div>
            );
          })}
        </div>

        {tenant?.id && (
          <>
            <div className="rg-section-title">Recibos</div>
            {(() => {
              const mesesPagados = Object.keys(form.pagos || {})
                .filter(ym => form.pagos[ym])
                .sort()
                .reverse();
              if (mesesPagados.length === 0) {
                return <div style={{ fontSize: 11.5, color: "var(--text-dim)", marginBottom: 14 }}>Todavía no hay ningún mes marcado como pagado y guardado.</div>;
              }
              return (
                <div style={{ display: "flex", flexDirection: "column", gap: 6, marginBottom: 14 }}>
                  {mesesPagados.map(ym => {
                    const [anioYm, mesYm] = ym.split("-").map(Number);
                    const numeroYaAsignado = form.recibos?.[ym];
                    const numeroMostrable = typeof numeroYaAsignado === "number" ? numeroYaAsignado : null;
                    return (
                      <div key={ym} style={{ display: "flex", alignItems: "center", justifyContent: "space-between", padding: "7px 10px", background: "var(--surface-alt)", borderRadius: 8 }}>
                        <span style={{ fontSize: 12 }}>
                          {MESES[mesYm - 1]} {anioYm}
                          {numeroMostrable && <span style={{ color: "var(--text-dim)", marginLeft: 6 }}>· Nº {String(numeroMostrable).padStart(3, "0")}/{anioYm}</span>}
                        </span>
                        <button type="button" className="rg-btn rg-btn-ghost" style={{ fontSize: 11, padding: "4px 10px" }} onClick={() => handleGenerarRecibo(ym)}>
                          Descargar recibo
                        </button>
                      </div>
                    );
                  })}
                </div>
              );
            })()}
          </>
        )}

        <div className="rg-section-title">Observaciones</div>
        <textarea className="rg-textarea" value={form.observaciones} onChange={(e) => set("observaciones", e.target.value)} placeholder="Notas adicionales…" />

        <div style={{ display: "flex", gap: 10, justifyContent: "flex-end", marginTop: 22 }}>
          <button className="rg-btn rg-btn-ghost" onClick={onCancel}>Cancelar</button>
          <button className="rg-btn" onClick={() => onSave({ ...form, renta: Number(form.renta) || 0, fianzaImporte: Number(form.fianzaImporte) || 0 })}>Guardar</button>
        </div>
      </div>
    </div>
  );
}
